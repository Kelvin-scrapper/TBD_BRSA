"""
TBD_BRSA scraper — Turkey Bank Deposits (BRSA Weekly Bulletin)
Source: https://www.bddk.org.tr/BultenHaftalik/en/Gelismis

Form flow (Advanced Analysis page):
  - Items panel: click Kalem-5731 (Natural Person 3+4) → JS KalemToggle(5731, ...)
  - Ownership panel: click Taraf-10005 (State) or Taraf-10007 (Domestic Private) → JS TarafSec(id, label)
  - Start date select (id=baslangicTarih): option index 591 → value "3.01.2014 00:00:00"
  - End date select (id=bitisTarih): option index 0 (most recent) → value "24.04.2026 00:00:00"
  - Currency select (id=CokluPara): USD
  - Column select (id=kalemSutunSec): TP=TRY, YP=FX
  - Click #gelismisRaporGetir → POST to /BultenHaftalik/en/Gelismis/GelismisRaporGetir

POST parameters (populated by JS into form):
  BaslangicTarihi, BitisTarihi, dil, SeciliParalar, Kalemler, Taraflar, kalemSutunSec
  __RequestVerificationToken (CSRF)

Returns:
  {"records": [{"date": "YYYY-WW", "state_try", "state_fx", "priv_try", "priv_fx"}, ...]}
  or {} on failure.

Usage:
  from scraper import fetch_rates
  data = fetch_rates()
"""

import asyncio
import os
import re
import sys
import warnings
from datetime import date, datetime, timedelta

import requests
from bs4 import BeautifulSoup

warnings.filterwarnings("ignore", message="Unverified HTTPS request")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

BASE_URL = "https://www.bddk.org.tr/BultenHaftalik/en/Gelismis"
POST_URL = "https://www.bddk.org.tr/BultenHaftalik/en/Gelismis/GelismisRaporGetir"

START_DATE_VALUE = "3.01.2014 00:00:00"
KALEMLER_ID = "5731"   # Natural Person (3+4)
CURRENCY = "USD"
STATE_ID = "10005"     # State ownership group
PRIV_DOM_ID = "10007"  # Domestic Private ownership group
TRY_COL = "TP"
FX_COL = "YP"

_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Referer": BASE_URL,
}

_STEALTH_JS = """
Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
window.chrome = {
    runtime: {onMessage:{addListener:function(){}}, connect:function(){}, sendMessage:function(){}},
    loadTimes:function(){}, csi:function(){}, app:{}
};
Object.defineProperty(navigator, 'plugins', {
    get: () => {
        var p = [
            {name:'Chrome PDF Plugin', filename:'internal-pdf-viewer', description:'Portable Document Format'},
            {name:'Chrome PDF Viewer', filename:'mhjfbmdgcfjbbpaeojofohoefgiehjai', description:''},
            {name:'Native Client', filename:'internal-nacl-plugin', description:''}
        ];
        p.__proto__ = PluginArray.prototype;
        return p;
    }
});
Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
Object.defineProperty(navigator, 'hardwareConcurrency', {get: () => 8});
Object.defineProperty(navigator, 'platform', {get: () => 'Win32'});
try {
    const origQuery = window.navigator.permissions.query.bind(navigator.permissions);
    window.navigator.permissions.query = (params) =>
        params.name === 'notifications'
            ? Promise.resolve({state: Notification.permission})
            : origQuery(params);
} catch(e) {}
"""


# ── Date conversion ───────────────────────────────────────────────────────────

def _to_week_period(d: date) -> str:
    """Convert a date to YYYY-WW = nth Friday of the year."""
    jan1 = date(d.year, 1, 1)
    days_to_first_friday = (4 - jan1.weekday()) % 7
    first_friday = jan1 + timedelta(days=days_to_first_friday)
    if d < first_friday:
        py = d.year - 1
        jan1_py = date(py, 1, 1)
        dtf = (4 - jan1_py.weekday()) % 7
        ff_py = jan1_py + timedelta(days=dtf)
        wn = (d - ff_py).days // 7 + 1
        return f"{py}-{wn:02d}"
    week_num = (d - first_friday).days // 7 + 1
    return f"{d.year}-{week_num:02d}"


def _parse_date(date_str: str) -> str | None:
    """Parse DD.MM.YYYY from BRSA table → YYYY-WW period string."""
    date_str = date_str.strip()
    m = re.match(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", date_str)
    if m:
        try:
            d = date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            return _to_week_period(d)
        except ValueError:
            pass
    return None


def _parse_value(s: str) -> float | None:
    """Parse BRSA table value: '39.610,50' → 39.61050 (remove comma)."""
    if not s:
        return None
    s = s.strip().replace(",", "").replace("\xa0", "").replace(" ", "")
    if not s or s in ("-", "--", "N/A", "NA", ""):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _parse_table_html(html: str, series_key: str) -> list[tuple[str, float | None]]:
    """
    Parse BRSA report HTML; return list of (period, value) tuples.
    Prefers TabloExcelGelismis table (full-precision values like '83.584,58').
    Falls back to any table with D.MM.YYYY dates in the first column.
    """
    soup = BeautifulSoup(html, "html.parser")
    records = []

    # Prefer the high-precision Excel export table
    preferred_ids = ["TabloExcelGelismis", "Tablo", "TabloExcelGelismis2"]
    candidate_tables = []
    for tid in preferred_ids:
        t = soup.find("table", {"id": tid})
        if t:
            candidate_tables.append(t)
    # Add any remaining tables as fallback
    for t in soup.find_all("table"):
        if t not in candidate_tables:
            candidate_tables.append(t)

    for table in candidate_tables:
        rows = table.find_all("tr")
        if len(rows) < 5:
            continue
        table_records = []
        for row in rows:
            cells = row.find_all(["td", "th"])
            if len(cells) < 2:
                continue
            date_text = cells[0].get_text(strip=True)
            if not re.match(r"\d{1,2}\.\d{1,2}\.\d{4}", date_text):
                continue
            val_text = cells[1].get_text(strip=True)   # second column is the value
            period = _parse_date(date_text)
            if period is None:
                continue
            value = _parse_value(val_text)
            table_records.append((period, value))

        if len(table_records) > len(records):
            records = table_records
            if len(records) > 100:
                break  # found a good table

    print(f"[scraper] {series_key}: parsed {len(records)} rows")
    return records


# ── Requests-based approach ───────────────────────────────────────────────────

def _get_page_token_and_dates(session: requests.Session) -> tuple[str, str, str]:
    """
    GET the BRSA page, extract CSRF token and end-date value.
    Returns (token, end_date_value, start_date_value).
    """
    r = session.get(BASE_URL, headers=_HEADERS, verify=False, timeout=30)
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")

    token_inp = soup.find("input", {"name": "__RequestVerificationToken"})
    token = token_inp["value"] if token_inp else ""

    # End date: first option in bitisTarih select (most recent)
    end_sel = soup.find("select", {"id": "bitisTarih"})
    end_opts = end_sel.find_all("option") if end_sel else []
    end_date_val = end_opts[0]["value"] if end_opts else "24.04.2026 00:00:00"

    # Start date: always 3.01.2014
    start_date_val = START_DATE_VALUE

    print(f"[scraper] CSRF token: {token[:20]}...")
    print(f"[scraper] End date value: {end_date_val}")
    return token, end_date_val, start_date_val


def _post_series(session: requests.Session, token: str,
                 start_val: str, end_val: str,
                 ownership_id: str, col_code: str,
                 series_key: str, downloads_dir: str) -> str | None:
    """POST to GelismisRaporGetir and return the response HTML."""
    payload = {
        "__RequestVerificationToken": token,
        "BaslangicTarihi": start_val,
        "BitisTarihi": end_val,
        "dil": "en",
        "SeciliParalar": CURRENCY,
        "Kalemler": KALEMLER_ID,
        "Taraflar": ownership_id,
        "kalemSutun": col_code,   # correct POST param (not kalemSutunSec)
    }
    post_headers = dict(_HEADERS)
    post_headers.update({
        "Content-Type": "application/x-www-form-urlencoded",
        "Origin": "https://www.bddk.org.tr",
    })

    print(f"[scraper] POST {series_key} (own={ownership_id}, col={col_code})...")
    r = session.post(POST_URL, data=payload, headers=post_headers, verify=False, timeout=90)
    print(f"[scraper] Response: {r.status_code}, {len(r.content)} bytes")

    debug_path = os.path.join(downloads_dir, f"debug_brsa_{series_key}.html")
    with open(debug_path, "w", encoding="utf-8", errors="replace") as f:
        f.write(r.text)

    if r.status_code == 200 and "<table" in r.text.lower():
        return r.text
    if r.status_code != 200:
        print(f"[scraper] ERROR: HTTP {r.status_code}")
    else:
        print(f"[scraper] WARNING: No table in response")
    return None


def _fetch_via_requests(downloads_dir: str) -> dict:
    """Fetch all 4 series using direct HTTP requests."""
    session = requests.Session()

    try:
        token, end_val, start_val = _get_page_token_and_dates(session)
    except Exception as e:
        print(f"[scraper] ERROR getting page: {e}")
        return {}

    series_configs = [
        ("state_try",  STATE_ID,    TRY_COL),
        ("state_fx",   STATE_ID,    FX_COL),
        ("priv_try",   PRIV_DOM_ID, TRY_COL),
        ("priv_fx",    PRIV_DOM_ID, FX_COL),
    ]

    all_data: dict[str, dict] = {}

    for series_key, ownership_id, col_code in series_configs:
        # Refresh token for each POST (server may invalidate after one use)
        try:
            token, end_val, start_val = _get_page_token_and_dates(session)
        except Exception:
            pass

        html = _post_series(session, token, start_val, end_val,
                            ownership_id, col_code, series_key, downloads_dir)
        if html:
            records = _parse_table_html(html, series_key)
            for period, value in records:
                if period not in all_data:
                    all_data[period] = {}
                all_data[period][series_key] = value
        else:
            print(f"[scraper] No data for {series_key}")

    return all_data


# ── Playwright-based fallback ─────────────────────────────────────────────────

async def _run_playwright(downloads_dir: str) -> dict:
    """Playwright fallback: use stealth Chrome, call JS functions, capture AJAX."""
    from playwright.async_api import async_playwright

    all_data: dict[str, dict] = {}
    series_configs = [
        ("state_try",  STATE_ID,    TRY_COL),
        ("state_fx",   STATE_ID,    FX_COL),
        ("priv_try",   PRIV_DOM_ID, TRY_COL),
        ("priv_fx",    PRIV_DOM_ID, FX_COL),
    ]

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            channel="chrome",
            headless=True,
            args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
        )
        ctx = await browser.new_context(
            ignore_https_errors=True,
            viewport={"width": 1366, "height": 768},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            locale="en-US",
        )
        page = await ctx.new_page()
        await page.add_init_script(_STEALTH_JS)

        print(f"[scraper] Playwright: loading {BASE_URL}...")
        await page.goto(BASE_URL, wait_until="domcontentloaded", timeout=60000)
        await page.wait_for_timeout(3000)

        page_html = await page.content()
        if "blocked" in page_html[:200].lower() or len(page_html) < 5000:
            print("[scraper] Playwright: page still blocked, saving debug")
            with open(os.path.join(downloads_dir, "debug_pw_blocked.html"), "w",
                      encoding="utf-8") as f:
                f.write(page_html)
            await browser.close()
            return {}

        # Get end date from bitisTarih select (first option)
        end_date_val = await page.evaluate("""
            (function() {
                var sel = document.getElementById('bitisTarih');
                return sel && sel.options.length ? sel.options[0].value : '24.04.2026 00:00:00';
            })()
        """)
        print(f"[scraper] End date: {end_date_val}")

        for series_key, ownership_id, col_code in series_configs:
            print(f"\n[scraper] Playwright series: {series_key}")
            captured_html: list[str] = []

            async def on_resp(response):
                url = response.url
                if "GelismisRaporGetir" in url or "gelismis" in url.lower():
                    try:
                        text = await response.text()
                        if "<table" in text.lower():
                            captured_html.append(text)
                    except Exception:
                        pass

            page.on("response", on_resp)

            own_label = "State" if ownership_id == STATE_ID else "Domestic Private"
            # Set up the form via JS — clear all previous state first
            await page.evaluate(f"""
                (function() {{
                    // ── Clear all previous selections ────────────────────────────────
                    document.getElementById('SecilenKalemler2').innerHTML = '';
                    document.getElementById('SecilenTaraflar2').innerHTML = '';
                    document.getElementById('kalemSutunDiv').innerHTML = '';  // critical: prevents column accumulation

                    // ── Select item 5731 (Natural Person 3+4) ────────────────────────
                    KalemToggle({KALEMLER_ID}, 'Natural Person (3+4)');

                    // ── Select ownership group ────────────────────────────────────────
                    TarafSec('{ownership_id}', '{own_label}');

                    // ── Set start date ────────────────────────────────────────────────
                    var startSel = document.getElementById('baslangicTarih');
                    if (startSel) {{
                        for (var i = 0; i < startSel.options.length; i++) {{
                            if (startSel.options[i].value.indexOf('3.01.2014') >= 0) {{
                                startSel.selectedIndex = i; break;
                            }}
                        }}
                    }}
                    var sh = document.getElementById('baslangicTarihHidden');
                    if (sh) sh.value = '{START_DATE_VALUE}';

                    // ── Set end date (first option = most recent) ─────────────────────
                    var endSel = document.getElementById('bitisTarih');
                    if (endSel && endSel.options.length) {{
                        endSel.selectedIndex = 0;
                        var eh = document.getElementById('bitisTarihHidden');
                        if (eh) eh.value = endSel.options[0].value;
                    }}

                    // ── Set language ──────────────────────────────────────────────────
                    var dil = document.getElementById('dilSecimi');
                    if (dil) dil.value = 'en';

                    // ── Set currency USD ──────────────────────────────────────────────
                    var paraSel = document.getElementById('CokluPara');
                    if (paraSel) {{
                        for (var j = 0; j < paraSel.options.length; j++) {{
                            paraSel.options[j].selected = (paraSel.options[j].value === 'USD');
                        }}
                    }}
                    var ph = document.getElementById('cokluparaHidden');
                    if (ph) ph.value = 'USD';

                    // ── Directly inject column input into kalemSutunDiv ───────────────
                    // (bypasses the accumulating click handler)
                    var ksd = document.getElementById('kalemSutunDiv');
                    if (ksd) ksd.innerHTML = '<input type="hidden" name="kalemSutun" value="{col_code}" />';
                }})();
            """)
            await page.wait_for_timeout(800)

            # Submit via the hidden form button directly (bypasses accumulating click handler)
            clicked = False
            for sel in ["#gelismisRaporGetirHidden", "#gelismisRaporGetir",
                        'button:has-text("GENERATE")', 'button:has-text("Generate")']:
                try:
                    await page.click(sel, timeout=5000)
                    print(f"[scraper] Clicked generate via: {sel}")
                    clicked = True
                    break
                except Exception:
                    pass
            if not clicked:
                await page.evaluate("document.getElementById('gelismisRaporGetirHidden').click()")

            try:
                await page.wait_for_load_state("networkidle", timeout=30000)
            except Exception:
                await page.wait_for_timeout(15000)

            page.remove_listener("response", on_resp)

            html = captured_html[-1] if captured_html else None
            if not html:
                ph = await page.content()
                if "<table" in ph.lower():
                    html = ph

            dbg = os.path.join(downloads_dir, f"debug_pw_{series_key}.html")
            page_content = await page.content()
            with open(dbg, "w", encoding="utf-8") as f:
                f.write(page_content)

            if html:
                records = _parse_table_html(html, series_key)
                for period, value in records:
                    if period not in all_data:
                        all_data[period] = {}
                    all_data[period][series_key] = value
            else:
                print(f"[scraper] No data for {series_key}")

            await page.wait_for_timeout(2000)

        await browser.close()

    return all_data


# ── Public API ────────────────────────────────────────────────────────────────

def fetch_rates(downloads_dir: str = "downloads") -> dict:
    """
    Fetch all 4 BRSA deposit rate series.
    Tries requests POST first; falls back to Playwright if needed.
    Returns {"records": [...]} or {} on failure.
    """
    os.makedirs(downloads_dir, exist_ok=True)

    print("[scraper] Trying direct POST via requests...")
    all_data = _fetch_via_requests(downloads_dir)

    if not all_data:
        print("[scraper] Requests failed. Trying Playwright fallback...")
        all_data = asyncio.run(_run_playwright(downloads_dir))

    if not all_data:
        return {}

    records = []
    for period in sorted(all_data.keys()):
        d = all_data[period]
        records.append({
            "date":      period,
            "state_try": d.get("state_try"),
            "state_fx":  d.get("state_fx"),
            "priv_try":  d.get("priv_try"),
            "priv_fx":   d.get("priv_fx"),
        })

    print(f"\n[scraper] Total records assembled: {len(records)}")
    return {"records": records} if records else {}


if __name__ == "__main__":
    result = fetch_rates()
    n = len(result.get("records", []))
    print(f"\nResult: {n} records")
    if n:
        recs = result["records"]
        print(f"First: {recs[0]}")
        print(f"Last:  {recs[-1]}")
