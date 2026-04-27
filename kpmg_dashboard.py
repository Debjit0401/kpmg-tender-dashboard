"""
KPMG TENDER DASHBOARD — STREAMLIT
===================================
INSTALL:
    pip install streamlit pandas selenium webdriver-manager plotly openpyxl requests beautifulsoup4

RUN:
    streamlit run kpmg_dashboard.py
"""

import time
import os
import re
import requests
from datetime import datetime

import pandas as pd
import plotly.express as px
import streamlit as st
from bs4 import BeautifulSoup

# Selenium — used only for JS-heavy sites
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager


# ══════════════════════════════════════════════════════
#  CONFIG
# ══════════════════════════════════════════════════════

EXCEL_FILE = "State_Tenders_Weblinks.xlsx"

DEFAULT_KEYWORDS = [
    "PMU", "Project Management Unit", "Consult", "Expert", "Partner",
    "Environment", "air quality", "NCAP", "Clean Air", "Climate",
    "Pollution", "CITIIS", "Sustainability", "SBM", "Swachh", "Capacity",
    "carbon", "net-zero", "Resiliance", "Mitigation", "Disaster",
    "Eco-system", "conservation", "renewable", "recycle", "circular",
    "Green", "Forest", "waste", "Nature", "Nbs",
    "consultancy", "consultant", "advisory", "knowledge partner",
    "technical assistance", "TSU", "capacity building", "training",
    "feasibility study", "DPR", "monitoring and evaluation", "M&E",
    "impact assessment", "policy support", "research study"
]

# Sites that serve plain HTML — no CAPTCHA, no JS needed
# "nicgep/app" in URL catches ALL NIC state portals in one rule
REQUESTS_FRIENDLY = [
    "nicgep/app",                           # catches ALL nicgep portals (Andaman, Assam, J&K etc.)
    "eprocure.gov.in",                      # CPPP central
    "mahatenders.gov.in",
    "tendersodisha.gov.in",
    "mptenders.gov.in",
    "uktenders.gov.in",
    "wbtenders.gov.in",
    "hptenders.gov.in",
    "tntenders.gov.in",
    "assamtenders.gov.in",
    "nagalandtenders.gov.in",
    "manipurtenders.gov.in",
    "mizoramtenders.gov.in",
    "meghalayatenders.gov.in",
    "jharkhandtenders.gov.in",
    "jktenders.gov.in",
    "pudutenders.gov.in",
    "tendersutl.gov.in",
    "dnhtenders.gov.in",
    "arunachaltenders.gov.in",
    "eprocure.andamannicobar.gov.in",
    "etenders.chd.nic.in",
    "eprocure.goa.gov.in",
    "eproc.punjab.gov.in",
    "eproc.rajasthan.gov.in",
    "www.tripuratenders.gov.in",
    "etender.up.nic.in",
    "etenders.kerala.gov.in",
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.5",
}


# ══════════════════════════════════════════════════════
#  PAGE CONFIG & STYLES
# ══════════════════════════════════════════════════════

st.set_page_config(page_title="KPMG Tender Intelligence", page_icon="🔷", layout="wide")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700;800&family=Source+Sans+3:wght@300;400;500;600&display=swap');

/* ── Base ── */
html, body, [class*="css"] {
    font-family: 'Source Sans 3', sans-serif;
    color: #1a1a2e;
}
.stApp {
    background: #f5f6f8;
    background-image: radial-gradient(circle at 100% 0%, rgba(0,51,141,0.04) 0%, transparent 60%),
                      radial-gradient(circle at 0% 100%, rgba(0,51,141,0.03) 0%, transparent 50%);
}

/* ── Scrollbar ── */
::-webkit-scrollbar { width: 6px; }
::-webkit-scrollbar-track { background: #f0f0f0; }
::-webkit-scrollbar-thumb { background: #00338D; border-radius: 3px; }

/* ── Header ── */
.dash-header {
    background: #00338D;
    background-image: linear-gradient(135deg, #001f5e 0%, #00338D 45%, #0046b8 100%);
    border-radius: 0 0 2px 2px;
    padding: 36px 48px 32px;
    margin-bottom: 28px;
    color: white;
    position: relative;
    overflow: hidden;
    box-shadow: 0 4px 24px rgba(0,51,141,0.22);
}
.dash-header::before {
    content: '';
    position: absolute;
    right: -40px; top: -40px;
    width: 260px; height: 260px;
    background: rgba(255,255,255,0.04);
    border-radius: 50%;
}
.dash-header::after {
    content: '';
    position: absolute;
    right: 80px; bottom: -60px;
    width: 160px; height: 160px;
    background: rgba(255,255,255,0.03);
    border-radius: 50%;
}
.dash-kpmg-logo {
    font-family: 'Playfair Display', serif;
    font-size: 0.72rem;
    font-weight: 700;
    letter-spacing: 6px;
    color: rgba(255,255,255,0.5);
    text-transform: uppercase;
    margin-bottom: 10px;
}
.dash-title {
    font-family: 'Playfair Display', serif;
    font-size: 2.1rem;
    font-weight: 800;
    color: #fff;
    margin: 0 0 8px;
    line-height: 1.15;
    letter-spacing: -0.3px;
}
.dash-title span { color: #7eb8ff; }
.dash-sub {
    font-size: 0.85rem;
    color: rgba(255,255,255,0.6);
    margin: 0;
    font-weight: 300;
    letter-spacing: 0.3px;
}
.dash-divider {
    width: 48px; height: 2px;
    background: #7eb8ff;
    margin: 14px 0;
    border-radius: 2px;
}

/* ── Stat cards ── */
.stat-card {
    background: white;
    border-radius: 4px;
    padding: 22px 20px 18px;
    text-align: left;
    box-shadow: 0 1px 3px rgba(0,0,0,0.07), 0 4px 16px rgba(0,0,0,0.04);
    margin-bottom: 16px;
    border-top: 3px solid #00338D;
    transition: box-shadow 0.2s;
    position: relative;
    overflow: hidden;
}
.stat-card::after {
    content: '';
    position: absolute;
    right: 16px; top: 14px;
    width: 40px; height: 40px;
    background: rgba(0,51,141,0.04);
    border-radius: 50%;
}
.stat-num {
    font-family: 'Playfair Display', serif;
    font-size: 2.4rem;
    font-weight: 800;
    line-height: 1;
    margin-bottom: 6px;
    color: #00338D;
}
.stat-lbl {
    font-size: 0.67rem;
    color: #888;
    text-transform: uppercase;
    letter-spacing: 1.6px;
    font-weight: 600;
}

/* ── Tender cards ── */
.t-card {
    background: white;
    border-left: 3px solid #00338D;
    border-radius: 4px;
    padding: 18px 22px;
    margin-bottom: 10px;
    box-shadow: 0 1px 3px rgba(0,0,0,0.06), 0 2px 8px rgba(0,0,0,0.03);
    transition: box-shadow 0.2s, transform 0.15s;
}
.t-card:hover {
    box-shadow: 0 4px 16px rgba(0,51,141,0.1);
    transform: translateY(-1px);
}
.t-card.high { border-left-color: #007a33; }
.t-card.med  { border-left-color: #c8820a; }
.t-card.low  { border-left-color: #bbb; }
.t-title {
    font-weight: 600;
    font-size: 0.93rem;
    color: #1a1a2e;
    margin-bottom: 9px;
    line-height: 1.4;
}
.t-meta {
    font-size: 0.75rem;
    color: #777;
    display: flex;
    flex-wrap: wrap;
    gap: 14px;
    margin-bottom: 9px;
}
.t-link {
    font-size: 0.75rem;
    color: #00338D;
    font-weight: 600;
    text-decoration: none;
    letter-spacing: 0.2px;
}
.t-link:hover { text-decoration: underline; }

/* ── Badges ── */
.badge {
    display: inline-block;
    background: #edf1fb;
    color: #00338D;
    border-radius: 2px;
    padding: 2px 9px;
    font-size: 0.67rem;
    font-weight: 700;
    margin-right: 5px;
    letter-spacing: 0.4px;
    text-transform: uppercase;
}
.badge.high { background: #e6f4ed; color: #007a33; }
.badge.med  { background: #fef5e4; color: #c8820a; }
.badge.src  { background: #f0ebfc; color: #5b21b6; }

/* ── Section headers ── */
.section-label {
    font-size: 0.65rem;
    font-weight: 700;
    letter-spacing: 2.5px;
    text-transform: uppercase;
    color: #00338D;
    margin-bottom: 12px;
    padding-bottom: 8px;
    border-bottom: 1px solid #e8ecf5;
}

/* ── Streamlit overrides ── */
.stButton > button {
    background: #00338D !important;
    color: white !important;
    border: none !important;
    border-radius: 2px !important;
    font-family: 'Source Sans 3', sans-serif !important;
    font-weight: 600 !important;
    letter-spacing: 0.4px !important;
    font-size: 0.88rem !important;
    padding: 0.5rem 1.2rem !important;
    transition: background 0.2s !important;
}
.stButton > button:hover { background: #001f5e !important; }

div[data-testid="stTextInput"] input,
div[data-testid="stTextArea"] textarea {
    border-radius: 2px !important;
    border: 1px solid #ccd3e0 !important;
    font-family: 'Source Sans 3', sans-serif !important;
    font-size: 0.88rem !important;
    background: #fff !important;
}
div[data-testid="stTextInput"] input:focus,
div[data-testid="stTextArea"] textarea:focus {
    border-color: #00338D !important;
    box-shadow: 0 0 0 2px rgba(0,51,141,0.1) !important;
}

.stTabs [data-baseweb="tab-list"] {
    gap: 0 !important;
    background: #fff;
    border-bottom: 2px solid #e0e6f0;
    padding: 0 4px;
}
.stTabs [data-baseweb="tab"] {
    font-family: 'Source Sans 3', sans-serif !important;
    font-weight: 600 !important;
    font-size: 0.82rem !important;
    letter-spacing: 0.5px !important;
    text-transform: uppercase !important;
    color: #666 !important;
    padding: 12px 20px !important;
    border-bottom: 3px solid transparent !important;
    border-radius: 0 !important;
    background: transparent !important;
    transition: color 0.15s !important;
}
.stTabs [aria-selected="true"] {
    color: #00338D !important;
    border-bottom-color: #00338D !important;
    background: transparent !important;
}

.stProgress > div > div > div {
    background: #00338D !important;
}

div[data-testid="stMarkdownContainer"] h3,
div[data-testid="stMarkdownContainer"] h4 {
    font-family: 'Playfair Display', serif !important;
    color: #00338D !important;
    font-weight: 700 !important;
}

div[data-testid="stDataFrame"] {
    border-radius: 4px !important;
    overflow: hidden;
    border: 1px solid #e0e6f0 !important;
}

.stAlert {
    border-radius: 4px !important;
    border-left-width: 4px !important;
}
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════
#  SESSION STATE
# ══════════════════════════════════════════════════════

defaults = {
    "results": [],
    "last_run": None,
    "log": [],
    "keywords": DEFAULT_KEYWORDS,
    "search_results": [],
    "last_search_kw": "",
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ══════════════════════════════════════════════════════
#  SCORING & CLASSIFICATION
# ══════════════════════════════════════════════════════

def get_score(title, keywords):
    t = title.lower()
    score = sum(1 for kw in keywords if kw.lower() in t)
    # Bonus for high-value terms
    if "consult" in t:                    score += 2
    if "pmu" in t or "tsu" in t:          score += 2
    if "dpr" in t or "feasibility" in t:  score += 1
    if "training" in t or "capacity" in t: score += 1
    if "evaluation" in t or "m&e" in t:   score += 1
    return score


def classify(title):
    t = title.lower()
    if "pmu" in t or "tsu" in t:           return "PMU/TSU"
    elif "consult" in t:                    return "Consultancy"
    elif "dpr" in t or "feasibility" in t: return "Study/DPR"
    elif "training" in t or "capacity" in t: return "Capacity Building"
    elif "evaluation" in t or "m&e" in t:  return "M&E"
    elif "advisory" in t:                  return "Advisory"
    else:                                   return "Other"


def matched_keywords(title, keywords):
    t = title.lower()
    return [kw for kw in keywords if kw.lower() in t]


# ══════════════════════════════════════════════════════
#  SCRAPER — requests (for plain HTML sites)
# ══════════════════════════════════════════════════════

def is_requests_friendly(url):
    return any(domain in url for domain in REQUESTS_FRIENDLY)


def scrape_with_requests(state, url, keywords, log_fn):
    results = []
    seen    = set()
    try:
        # For CPPP, use homepage which has tender list without CAPTCHA
        # For CPPP use homepage (no CAPTCHA); for nicgep portals use as-is
        fetch_url = url
        if url.rstrip("/").endswith("eprocure.gov.in/eprocure/app") or "eprocure.gov.in/eprocure/app" == url.split("?")[0].rstrip("/"):
            fetch_url = "https://eprocure.gov.in/eprocure/app"

        # Build base URL for relative links  e.g. https://eprocure.andamannicobar.gov.in
        import re as _re
        base_match = _re.match(r"(https?://[^/]+)", fetch_url)
        base_domain = base_match.group(1) if base_match else ""

        r = requests.get(fetch_url, headers=HEADERS, timeout=20, verify=False)
        r.raise_for_status()
        soup = BeautifulSoup(r.text, "html.parser")

        for row in soup.find_all("tr"):
            cells = row.find_all("td")
            if len(cells) < 2:
                continue
            link_tag = row.find("a", href=True)
            if not link_tag:
                continue
            title = link_tag.get_text(strip=True)
            href  = link_tag.get("href", "")
            if not title or len(title) < 10:
                continue
            if title.lower() in ["more...", "back", "home", "corrigendum", "date extension"]:
                continue

            # Build absolute URL correctly for all nicgep portals
            if href.startswith("http"):
                full_url = href
            elif href.startswith("/"):
                full_url = base_domain + href
            else:
                full_url = base_domain + "/" + href

            if not any(kw.lower() in title.lower() for kw in keywords):
                continue

            score = get_score(title, keywords)
            if score < 1:
                continue

            if full_url not in seen:
                seen.add(full_url)
                ref_no       = cells[1].get_text(strip=True) if len(cells) > 1 else ""
                closing_date = cells[2].get_text(strip=True) if len(cells) > 2 else ""
                results.append({
                    "state":    state,
                    "title":    title,
                    "category": classify(title),
                    "score":    score,
                    "matched":  ", ".join(matched_keywords(title, keywords)),
                    "ref_no":   ref_no,
                    "closing":  closing_date,
                    "link":     full_url,
                    "method":   "requests",
                    "time":     datetime.now().strftime("%Y-%m-%d %H:%M"),
                })
        log_fn(f"  ✅ requests: {len(results)} found")
    except Exception as e:
        log_fn(f"  ❌ requests error: {e}")
    return results


# ══════════════════════════════════════════════════════
#  SCRAPER — Selenium (for JS-heavy sites)
# ══════════════════════════════════════════════════════

def setup_driver():
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-gpu")
    options.add_argument("--remote-debugging-port=9222")

    import platform
    if platform.system() == "Linux" and os.path.exists("/usr/bin/chromium"):
        # Streamlit Cloud — use system chromium
        options.binary_location = "/usr/bin/chromium"
        return webdriver.Chrome(service=Service("/usr/bin/chromedriver"), options=options)
    elif platform.system() == "Linux" and os.path.exists("/usr/bin/chromium-browser"):
        options.binary_location = "/usr/bin/chromium-browser"
        return webdriver.Chrome(service=Service("/usr/bin/chromedriver"), options=options)
    else:
        # Local machine — auto-download via webdriver_manager
        return webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)


def scrape_with_selenium(driver, state, url, keywords, log_fn):
    results = []
    seen    = set()
    try:
        driver.get(url)
        time.sleep(5)

        # Try to find and click "Active Tenders" or similar link
        for text in ["Active Tenders", "Latest Tenders", "Open Tenders", "Active Tender"]:
            try:
                el = driver.find_element(By.PARTIAL_LINK_TEXT, text)
                el.click()
                time.sleep(4)
                break
            except:
                pass

        # Collect all anchor tags
        elements = driver.find_elements(By.XPATH, "//a")
        for el in elements:
            title = (el.text or "").strip()
            link  = el.get_attribute("href") or ""
            if not title or len(title) < 10 or not link:
                continue
            if not any(kw.lower() in title.lower() for kw in keywords):
                continue
            score = get_score(title, keywords)
            if score < 1:
                continue
            if link not in seen:
                seen.add(link)
                results.append({
                    "state":    state,
                    "title":    title,
                    "category": classify(title),
                    "score":    score,
                    "matched":  ", ".join(matched_keywords(title, keywords)),
                    "ref_no":   "",
                    "closing":  "",
                    "link":     link,
                    "method":   "selenium",
                    "time":     datetime.now().strftime("%Y-%m-%d %H:%M"),
                })
        log_fn(f"  ✅ selenium: {len(results)} found")
    except Exception as e:
        log_fn(f"  ❌ selenium error: {e}")
    return results


# ══════════════════════════════════════════════════════
#  SCRAPE A SINGLE CUSTOM URL
# ══════════════════════════════════════════════════════

def parse_html_for_tenders(html, url, keywords, log_fn):
    """Parse HTML and extract tenders matching keywords (or all if no keywords)."""
    soup    = BeautifulSoup(html, "html.parser")
    base    = re.match(r"(https?://[^/]+)", url)
    base_url = base.group(1) if base else ""
    seen    = set()
    results = []

    # Try table rows first
    rows = soup.find_all("tr")
    for row in rows:
        cells    = row.find_all("td")
        link_tag = row.find("a", href=True)
        if not link_tag:
            continue
        title = link_tag.get_text(strip=True)
        href  = link_tag.get("href", "")
        if not title or len(title) < 10:
            continue
        if keywords and not any(kw.lower() in title.lower() for kw in keywords):
            continue
        full_url = href if href.startswith("http") else base_url + href
        if full_url not in seen:
            seen.add(full_url)
            results.append({
                "state":    "Custom URL",
                "title":    title,
                "category": classify(title),
                "score":    get_score(title, keywords) if keywords else 0,
                "matched":  ", ".join(matched_keywords(title, keywords)) if keywords else "—",
                "ref_no":   cells[1].get_text(strip=True) if len(cells) > 1 else "",
                "closing":  cells[2].get_text(strip=True) if len(cells) > 2 else "",
                "link":     full_url,
                "method":   "requests",
                "time":     datetime.now().strftime("%Y-%m-%d %H:%M"),
            })

    # If no table rows found, try scanning ALL anchor tags (for JS-rendered lists)
    if not results:
        log_fn("  ℹ️ No table rows found — scanning all links on page...")
        for link_tag in soup.find_all("a", href=True):
            title = link_tag.get_text(strip=True)
            href  = link_tag.get("href", "")
            if not title or len(title) < 10:
                continue
            if keywords and not any(kw.lower() in title.lower() for kw in keywords):
                continue
            full_url = href if href.startswith("http") else base_url + href
            if full_url not in seen and full_url != url:
                seen.add(full_url)
                results.append({
                    "state":    "Custom URL",
                    "title":    title,
                    "category": classify(title),
                    "score":    get_score(title, keywords) if keywords else 0,
                    "matched":  ", ".join(matched_keywords(title, keywords)) if keywords else "—",
                    "ref_no":   "",
                    "closing":  "",
                    "link":     full_url,
                    "method":   "requests",
                    "time":     datetime.now().strftime("%Y-%m-%d %H:%M"),
                })
    return results


def scrape_custom_url(url, keywords, log_fn):
    """Scrape any pasted URL — handles SSL errors, hash URLs, JS pages."""
    log_fn(f"🔗 Scraping: {url}")

    # Strip hash fragment for requests (browser handles #, requests doesn't)
    fetch_url = url.split("#")[0]
    hash_part = url[len(fetch_url):]  # e.g. #upcomingTenders
    if hash_part:
        log_fn(f"  ℹ️ Hash detected ({hash_part}) — will scroll to section via Selenium too")

    # ── Try 1: requests with SSL verification ──
    try:
        r = requests.get(fetch_url, headers=HEADERS, timeout=20, verify=True)
        r.raise_for_status()
        results = parse_html_for_tenders(r.text, url, keywords, log_fn)
        if results:
            log_fn(f"  ✅ requests (verified SSL): {len(results)} found")
            return results
        log_fn("  ⚠️ requests got page but found 0 tenders — page may be JS-rendered")
    except Exception as e:
        log_fn(f"  ⚠️ requests (verified) failed: {str(e)[:80]}")

    # ── Try 2: requests with SSL verification DISABLED (fixes certificate errors) ──
    try:
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        r = requests.get(fetch_url, headers=HEADERS, timeout=20, verify=False)
        r.raise_for_status()
        results = parse_html_for_tenders(r.text, url, keywords, log_fn)
        if results:
            log_fn(f"  ✅ requests (SSL disabled): {len(results)} found")
            return results
        log_fn("  ⚠️ Got page (SSL disabled) but 0 tenders — trying Selenium...")
    except Exception as e:
        log_fn(f"  ⚠️ requests (SSL disabled) failed: {str(e)[:80]}")

    # ── Try 3: Selenium — handles JS rendering and hash navigation ──
    log_fn("  🌐 Trying Selenium (headless browser)...")
    try:
        driver = setup_driver()
        driver.get(url)   # Use full URL with hash — Selenium handles it natively
        time.sleep(4)

        # If there's a hash, try clicking the matching tab/section
        if hash_part:
            section = hash_part.lstrip("#")
            for attempt in [
                f'a[href="{hash_part}"]',
                f'#{section}',
                f'[id="{section}"]',
                f'[data-target="#{section}"]',
            ]:
                try:
                    el = driver.find_element(By.CSS_SELECTOR, attempt)
                    driver.execute_script("arguments[0].click();", el)
                    time.sleep(2)
                    break
                except:
                    pass

        # Scroll down to load lazy content
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(2)

        html    = driver.page_source
        results = parse_html_for_tenders(html, url, keywords, log_fn)

        if not results:
            # Last resort: grab ALL visible link text from Selenium elements directly
            log_fn("  ℹ️ Trying direct element scan...")
            seen2 = set()
            for el in driver.find_elements(By.XPATH, "//a"):
                title = (el.text or "").strip()
                link  = el.get_attribute("href") or ""
                if not title or len(title) < 10 or not link:
                    continue
                if keywords and not any(kw.lower() in title.lower() for kw in keywords):
                    continue
                if link not in seen2:
                    seen2.add(link)
                    results.append({
                        "state":    "Custom URL",
                        "title":    title,
                        "category": classify(title),
                        "score":    get_score(title, keywords) if keywords else 0,
                        "matched":  ", ".join(matched_keywords(title, keywords)) if keywords else "—",
                        "ref_no":   "",
                        "closing":  "",
                        "link":     link,
                        "method":   "selenium",
                        "time":     datetime.now().strftime("%Y-%m-%d %H:%M"),
                    })

        driver.quit()
        log_fn(f"  ✅ Selenium: {len(results)} found")
        return results

    except Exception as e:
        log_fn(f"  ❌ Selenium failed: {str(e)[:120]}")
        try:
            driver.quit()
        except:
            pass

    return []


# ══════════════════════════════════════════════════════
#  LOAD PORTALS FROM EXCEL
# ══════════════════════════════════════════════════════

def load_portals(excel_path):
    try:
        xl      = pd.read_excel(excel_path, sheet_name=None)
        df      = xl["EProc Portals"]
        portals = df.iloc[1:][["Unnamed: 1", "Unnamed: 2"]].dropna()
        portals.columns = ["state", "url"]
        portals = portals[portals["url"].str.startswith("http", na=False)]
        return portals.to_dict("records")
    except Exception as e:
        st.error(f"❌ Could not load Excel: {e}")
        return []


# ══════════════════════════════════════════════════════
#  FULL SCAN
# ══════════════════════════════════════════════════════

def run_full_scan(excel_path, keywords, log_fn, progress_fn):
    portals = load_portals(excel_path)
    if not portals:
        return []

    all_res = []
    total   = len(portals)

    log_fn(f"🚀 Scanning {total} portals using smart multi-method scraper...")

    for i, p in enumerate(portals):
        pct = int((i / total) * 100)
        progress_fn(pct, f"{p['state']} ({i+1}/{total})")
        log_fn(f"🔍 {p['state']} — {p['url'][:60]}...")

        # Use the same robust 3-attempt logic as Scan URL tab:
        # Try 1: requests + verified SSL
        # Try 2: requests + SSL disabled  (fixes certificate errors)
        # Try 3: Selenium headless        (handles JS-rendered pages)
        raw = scrape_custom_url(p["url"], keywords, log_fn)

        # Patch the "state" field from "Custom URL" → actual state name
        for r in raw:
            r["state"] = p["state"]
        all_res.extend(raw)
        time.sleep(0.8)

    progress_fn(100, "✅ Scan complete!")
    return all_res


# ══════════════════════════════════════════════════════
#  UI — HEADER
# ══════════════════════════════════════════════════════

st.markdown("""
<div class="dash-header">
    <div class="dash-kpmg-logo">KPMG · Intelligence Platform</div>
    <div class="dash-title">Tender <span>Discovery</span> Dashboard</div>
    <div class="dash-divider"></div>
    <div class="dash-sub">State e-procurement portals &nbsp;·&nbsp; Smart keyword matching &nbsp;·&nbsp; Multi-method live scan</div>
</div>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════
#  UI — TABS
# ══════════════════════════════════════════════════════

tab_scan, tab_search, tab_url, tab_results = st.tabs([
    "⚡ Full Scan", "🔎 Keyword Search", "🔗 Scan a URL", "📊 Results"
])


# ══════════════════════════════════════════════════════
#  TAB 1 — FULL SCAN
# ══════════════════════════════════════════════════════

with tab_scan:
    col_l, col_r = st.columns([2, 1])

    with col_l:
        excel_path = st.text_input("Excel File Path", value=EXCEL_FILE)

        st.markdown("**Keywords** (edit freely — one per line)")
        kw_text = st.text_area(
            "kw", value="\n".join(st.session_state.keywords),
            height=200, label_visibility="collapsed"
        )
        keywords_live = [k.strip() for k in kw_text.strip().split("\n") if k.strip()]

        scan_btn = st.button("🚀 Start Full Scan", use_container_width=True)

    with col_r:
        st.markdown('<div class="section-label">How it works</div>', unsafe_allow_html=True)
        st.markdown("""
        Every portal now uses the **same smart 3-attempt engine** as Scan URL:
        - **Attempt 1** — fast `requests` + verified SSL
        - **Attempt 2** — `requests` with SSL disabled (fixes certificate errors)
        - **Attempt 3** — headless Selenium for JS-rendered pages
        
        Results are scored, classified and deduplicated automatically.
        """)

    if scan_btn:
        st.session_state.keywords = keywords_live
        st.session_state.log      = []
        st.session_state.results  = []

        log_area  = st.empty()
        prog_bar  = st.progress(0, text="Starting...")

        def log_fn(msg):
            st.session_state.log.append(msg)
            log_area.markdown(
                "<br>".join(
                    f'<span style="font-size:0.8rem;color:#444;">{l}</span>'
                    for l in st.session_state.log[-25:]
                ),
                unsafe_allow_html=True
            )

        def progress_fn(pct, txt):
            prog_bar.progress(pct, text=txt)

        results = run_full_scan(excel_path, keywords_live, log_fn, progress_fn)
        st.session_state.results  = results
        st.session_state.last_run = datetime.now().strftime("%d %b %Y, %H:%M:%S")

        if results:
            st.success(f"✅ Found {len(results)} matching tenders! Go to **Results** tab.")
        else:
            st.warning("No matching tenders found. Try broader keywords.")


# ══════════════════════════════════════════════════════
#  TAB 2 — KEYWORD SEARCH (search within already-fetched results OR re-scan)
# ══════════════════════════════════════════════════════

with tab_search:
    st.markdown("### 🔎 Search by New Keyword")
    st.markdown("Search within already-fetched results, or run a fresh targeted scan.")

    new_kw = st.text_input("Enter keyword", placeholder="e.g. solar, GIS, water, sanitation...")

    c1, c2 = st.columns(2)
    with c1:
        search_existing = st.button("🔍 Search in Current Results", use_container_width=True)
    with c2:
        search_fresh = st.button("🌐 Fresh Scan with this Keyword", use_container_width=True)

    if search_existing and new_kw:
        if not st.session_state.results:
            st.warning("No results loaded yet. Run Full Scan first or use Fresh Scan.")
        else:
            kw = new_kw.strip().lower()
            hits = [r for r in st.session_state.results if kw in r["title"].lower()]
            st.session_state.search_results  = hits
            st.session_state.last_search_kw  = new_kw
            st.success(f"Found **{len(hits)}** results matching '{new_kw}'")

    if search_fresh and new_kw:
        excel_path2 = st.text_input("Excel path for fresh scan", value=EXCEL_FILE, key="excel2")
        portals = load_portals(excel_path2)
        log2    = st.empty()
        prog2   = st.progress(0)
        fresh_log = []

        def log2_fn(msg):
            fresh_log.append(msg)
            log2.markdown(
                "<br>".join(f'<span style="font-size:0.8rem;color:#444;">{l}</span>' for l in fresh_log[-15:]),
                unsafe_allow_html=True
            )

        with st.spinner(f"Scanning all portals for '{new_kw}'..."):
            res = run_full_scan(excel_path2, [new_kw], log2_fn, lambda p, t: prog2.progress(p, text=t))

        st.session_state.search_results = res
        st.session_state.last_search_kw = new_kw
        st.success(f"Found **{len(res)}** results for '{new_kw}'")

    # Show search results
    if st.session_state.search_results:
        st.markdown(f"#### Results for: `{st.session_state.last_search_kw}`")
        sr = pd.DataFrame(st.session_state.search_results)
        st.dataframe(sr[["state","title","category","score","closing","link","time"]],
                     use_container_width=True, hide_index=True,
                     column_config={"link": st.column_config.LinkColumn("Link")})
        st.download_button(
            "⬇️ Download these results",
            data=sr.to_csv(index=False).encode(),
            file_name=f"search_{new_kw}_{datetime.now().strftime('%Y%m%d')}.csv",
            mime="text/csv"
        )


# ══════════════════════════════════════════════════════
#  BIHAR SEARCH — uses Selenium to type keyword into
#  the portal's own search box and read results
# ══════════════════════════════════════════════════════

BIHAR_URL = "https://eproc2.bihar.gov.in/EPSV2Web/openarea/tenderListingPage.action"

def search_bihar_portal(keyword, log_fn):
    """
    Opens Bihar e-procurement portal, types keyword into the
    tender search box, submits, and scrapes the results table.
    """
    results = []
    driver  = None
    try:
        log_fn("🌐 Opening Bihar e-procurement portal...")
        driver = setup_driver()

        # Disable SSL errors in Chrome too
        driver.execute_cdp_cmd("Security.setIgnoreCertificateErrors", {"ignore": True})

        driver.get(BIHAR_URL)
        time.sleep(4)
        log_fn("✅ Page loaded")

        # ── Try to find the search/filter input ──
        search_input = None
        selectors = [
            'input[name="tenderTitle"]',
            'input[placeholder*="earch"]',
            'input[placeholder*="ender"]',
            'input[type="text"]',
            '#tenderTitle',
            '#searchText',
            'input[name="searchText"]',
        ]
        for sel in selectors:
            try:
                el = driver.find_element(By.CSS_SELECTOR, sel)
                if el.is_displayed():
                    search_input = el
                    log_fn(f"  ✅ Found search box: {sel}")
                    break
            except:
                pass

        if not search_input:
            # Try XPath for any visible text input
            try:
                inputs = driver.find_elements(By.XPATH, "//input[@type='text' and not(@readonly)]")
                for inp in inputs:
                    if inp.is_displayed():
                        search_input = inp
                        log_fn("  ✅ Found search box via XPath")
                        break
            except:
                pass

        if not search_input:
            log_fn("  ❌ Could not find search input box on Bihar portal")
            # Fallback: scrape whatever is on the page
            log_fn("  ℹ️ Falling back to scraping visible tenders on page...")
            html = driver.page_source
            driver.quit()
            return parse_html_for_tenders(html, BIHAR_URL, [keyword], log_fn)

        # ── Type the keyword ──
        search_input.clear()
        search_input.send_keys(keyword)
        log_fn(f"  ⌨️ Typed keyword: '{keyword}'")
        time.sleep(1)

        # ── Click the Search button ──
        search_btn = None
        btn_selectors = [
            'button[type="submit"]',
            'input[type="submit"]',
            'input[value="Search"]',
            'button:contains("Search")',
            '.searchBtn',
            '#searchBtn',
            'input[value="Go"]',
        ]
        for sel in btn_selectors:
            try:
                el = driver.find_element(By.CSS_SELECTOR, sel)
                if el.is_displayed():
                    search_btn = el
                    break
            except:
                pass

        if not search_btn:
            try:
                btns = driver.find_elements(By.XPATH,
                    "//button[contains(translate(text(),'SEARCH','search'),'search')] | "
                    "//input[@type='submit'] | "
                    "//button[@type='submit']"
                )
                for b in btns:
                    if b.is_displayed():
                        search_btn = b
                        break
            except:
                pass

        if search_btn:
            driver.execute_script("arguments[0].click();", search_btn)
            log_fn("  🖱️ Clicked Search button")
        else:
            # Try pressing Enter
            from selenium.webdriver.common.keys import Keys
            search_input.send_keys(Keys.RETURN)
            log_fn("  ⌨️ Pressed Enter to search")

        time.sleep(4)  # Wait for results to load

        # ── Scrape the results ──
        html    = driver.page_source
        results = parse_html_for_tenders(html, BIHAR_URL, [keyword], log_fn)

        if not results:
            # Direct element scan as fallback
            log_fn("  ℹ️ HTML parse found 0 — scanning live DOM...")
            seen2 = set()
            for el in driver.find_elements(By.XPATH, "//a | //td"):
                text = (el.text or "").strip()
                if not text or len(text) < 10:
                    continue
                if keyword.lower() not in text.lower():
                    continue
                href = ""
                try:
                    href = el.get_attribute("href") or ""
                except:
                    pass
                if text not in seen2:
                    seen2.add(text)
                    results.append({
                        "state":    "Bihar",
                        "title":    text,
                        "category": classify(text),
                        "score":    get_score(text, [keyword]),
                        "matched":  keyword,
                        "ref_no":   "",
                        "closing":  "",
                        "link":     href or BIHAR_URL,
                        "method":   "selenium-dom",
                        "time":     datetime.now().strftime("%Y-%m-%d %H:%M"),
                    })

        driver.quit()
        log_fn(f"✅ Bihar search complete — {len(results)} tenders found")

    except Exception as e:
        log_fn(f"❌ Bihar search error: {str(e)[:150]}")
        try:
            driver.quit()
        except:
            pass

    return results


# ══════════════════════════════════════════════════════
#  TAB 3 — SEARCH ANY PORTAL BY KEYWORD
# ══════════════════════════════════════════════════════

with tab_url:
    st.markdown("### 🔗 Search a Portal by Keyword")
    st.markdown(
        "Paste a tender portal URL, type your keyword — "
        "the tool will open the portal, type the keyword into its **own search box**, and return results."
    )

    col_u, col_k = st.columns([3, 2])
    with col_u:
        custom_url = st.text_input(
            "Portal URL",
            value="https://eproc2.bihar.gov.in/EPSV2Web/openarea/tenderListingPage.action#upcomingTenders",
            placeholder="https://eproc2.bihar.gov.in/..."
        )
    with col_k:
        search_keyword = st.text_input(
            "Keyword to search",
            placeholder="e.g. consultancy, PMU, environment"
        )

    st.markdown(
        '<p style="font-size:0.8rem;color:#888;">💡 The tool detects Bihar portal automatically and uses its native search box. '
        'For other portals it tries the same approach.</p>',
        unsafe_allow_html=True
    )

    scan_url_btn = st.button("🔍 Search this Portal", use_container_width=False)

    if scan_url_btn:
        if not custom_url:
            st.warning("Please paste a portal URL.")
        elif not search_keyword:
            st.warning("Please enter a keyword to search.")
        else:
            url_log  = []
            url_area = st.empty()

            def url_log_fn(msg):
                url_log.append(msg)
                url_area.markdown(
                    "<br>".join(
                        f'<span style="font-size:0.8rem;color:#444;">{l}</span>'
                        for l in url_log[-15:]
                    ),
                    unsafe_allow_html=True
                )

            with st.spinner(f"Searching for '{search_keyword}' on portal..."):
                # Bihar gets its own dedicated function
                if "bihar.gov.in" in custom_url:
                    url_results = search_bihar_portal(search_keyword.strip(), url_log_fn)
                else:
                    url_results = scrape_custom_url(custom_url, [search_keyword.strip()], url_log_fn)

            if url_results:
                st.success(f"✅ Found **{len(url_results)}** tenders matching '{search_keyword}'")
                df_url = pd.DataFrame(url_results)

                # Show cards
                for _, t in df_url.iterrows():
                    cls = "high" if t["score"] >= 5 else ("med" if t["score"] >= 2 else "low")
                    st.markdown(f"""
                    <div class="t-card {cls}">
                        <div class="t-title">{t['title']}</div>
                        <div class="t-meta">
                            <span>🏛️ {t.get('state','')}</span>
                            <span>📁 {t.get('ref_no','')}</span>
                            <span>⏰ {t.get('closing','')}</span>
                        </div>
                        <span class="badge">Score: {t['score']}</span>
                        <span class="badge src">{t.get('method','')}</span>
                        <br><br>
                        <a class="t-link" href="{t['link']}" target="_blank">🔗 Open Tender →</a>
                    </div>
                    """, unsafe_allow_html=True)

                col_dl, col_add = st.columns(2)
                with col_dl:
                    st.download_button(
                        "⬇️ Download CSV",
                        data=df_url.to_csv(index=False).encode(),
                        file_name=f"bihar_{search_keyword}_{datetime.now().strftime('%Y%m%d')}.csv",
                        mime="text/csv",
                    )
                with col_add:
                    if st.button("➕ Add to main Results"):
                        st.session_state.results.extend(url_results)
                        st.success("Added to Results tab!")
            else:
                st.warning(
                    f"No tenders found for '{search_keyword}'. "
                    "The portal may use a different search mechanism — check the log above."
                )


# ══════════════════════════════════════════════════════
#  TAB 4 — RESULTS DASHBOARD
# ══════════════════════════════════════════════════════

with tab_results:
    results = st.session_state.results

    if not results:
        st.markdown("""
        <div style="text-align:center;padding:80px 20px;">
            <div style="font-size:3.5rem;margin-bottom:16px;">📋</div>
            <div style="font-size:1.2rem;font-weight:700;color:#00338D;margin-bottom:8px;">No results yet</div>
            <div style="font-size:0.9rem;color:#888;">Run a Full Scan or search by keyword to populate this tab</div>
        </div>
        """, unsafe_allow_html=True)
        st.stop()

    df = pd.DataFrame(results).sort_values("score", ascending=False)

    # Last run info + download
    col_info, col_dl = st.columns([3, 1])
    with col_info:
        if st.session_state.last_run:
            st.markdown(f"**Last scan:** {st.session_state.last_run} &nbsp;·&nbsp; **{len(df)} total opportunities**")
    with col_dl:
        st.download_button(
            "⬇️ Download All (CSV)",
            data=df.to_csv(index=False).encode(),
            file_name=f"KPMG_Tenders_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
            mime="text/csv",
            use_container_width=True,
        )

    # ── STAT CARDS ──
    c1, c2, c3, c4, c5 = st.columns(5)
    high  = len(df[df["score"] >= 5])
    med   = len(df[(df["score"] >= 2) & (df["score"] < 5)])
    req_c = len(df[df["method"] == "requests"]) if "method" in df.columns else 0
    sel_c = len(df[df["method"] == "selenium"]) if "method" in df.columns else 0

    with c1: st.markdown(f'<div class="stat-card"><div class="stat-num">{len(df)}</div><div class="stat-lbl">Total Opportunities</div></div>', unsafe_allow_html=True)
    with c2: st.markdown(f'<div class="stat-card"><div class="stat-num" style="color:#00aa44">{high}</div><div class="stat-lbl">High Value (≥5)</div></div>', unsafe_allow_html=True)
    with c3: st.markdown(f'<div class="stat-card"><div class="stat-num" style="color:#f59e0b">{med}</div><div class="stat-lbl">Medium Value</div></div>', unsafe_allow_html=True)
    with c4: st.markdown(f'<div class="stat-card"><div class="stat-num" style="color:#7c3aed">{req_c}</div><div class="stat-lbl">Via Requests</div></div>', unsafe_allow_html=True)
    with c5: st.markdown(f'<div class="stat-card"><div class="stat-num" style="color:#0050c8">{sel_c}</div><div class="stat-lbl">Via Selenium</div></div>', unsafe_allow_html=True)

    st.markdown("")

    # ── CHARTS ──
    col_l2, col_r2 = st.columns(2)
    with col_l2:
        st.markdown("#### Opportunities by Category")
        fig_cat = px.bar(
            df["category"].value_counts().reset_index(),
            x="count", y="category", orientation="h",
            color="count", color_continuous_scale=["#a0c0ff", "#00338D"],
        )
        fig_cat.update_layout(paper_bgcolor="white", plot_bgcolor="white",
                              margin=dict(l=10,r=10,t=10,b=10), coloraxis_showscale=False)
        st.plotly_chart(fig_cat, use_container_width=True)

    with col_r2:
        st.markdown("#### State Distribution")
        fig_state = px.pie(df, names="state", color_discrete_sequence=px.colors.sequential.Blues_r)
        fig_state.update_layout(paper_bgcolor="white", margin=dict(l=10,r=10,t=10,b=10))
        st.plotly_chart(fig_state, use_container_width=True)

    st.markdown("---")

    # ── FOCUS: BIHAR & ARUNACHAL ──
    focus = df[df["state"].str.contains("Bihar|Arunachal", case=False, na=False)]
    if not focus.empty:
        st.markdown("#### 🎯 Bihar & Arunachal Pradesh")
        st.dataframe(focus[["state","title","category","score","matched","closing","link"]],
                     use_container_width=True, hide_index=True,
                     column_config={"link": st.column_config.LinkColumn("Link")})
        st.markdown("")

    # ── FILTERS ──
    st.markdown("#### 📋 All Opportunities")
    f1, f2, f3 = st.columns(3)
    with f1:
        state_f = st.multiselect("State", sorted(df["state"].unique()))
    with f2:
        cat_f   = st.multiselect("Category", sorted(df["category"].unique()))
    with f3:
        min_sc  = st.slider("Min Score", 0, 10, 1)

    filtered = df.copy()
    if state_f:   filtered = filtered[filtered["state"].isin(state_f)]
    if cat_f:     filtered = filtered[filtered["category"].isin(cat_f)]
    filtered = filtered[filtered["score"] >= min_sc]

    st.markdown(f"Showing **{len(filtered)}** results")

    view = st.radio("View", ["Cards", "Table"], horizontal=True, label_visibility="collapsed")

    if view == "Cards":
        for _, t in filtered.iterrows():
            cls   = "high" if t["score"] >= 5 else ("med" if t["score"] >= 2 else "low")
            badge = f'<span class="badge {cls}">{t["category"]}</span>'
            score_b = f'<span class="badge">Score: {t["score"]}</span>'
            src_b   = f'<span class="badge src">{t.get("method","")}</span>'
            kw_b    = f'<span style="font-size:0.75rem;color:#555;">🔑 {t.get("matched","")}</span>' if t.get("matched") else ""
            st.markdown(f"""
            <div class="t-card {cls}">
                <div class="t-title">{t['title']}</div>
                <div class="t-meta">
                    <span>🏛️ {t['state']}</span>
                    <span>📁 {t.get('ref_no','')}</span>
                    <span>⏰ {t.get('closing','')}</span>
                    <span>🕐 {t['time']}</span>
                </div>
                <div style="margin-bottom:6px;">{badge}{score_b}{src_b}</div>
                {kw_b}
                <br>
                <a class="t-link" href="{t['link']}" target="_blank">🔗 Open Tender →</a>
            </div>
            """, unsafe_allow_html=True)
    else:
        st.dataframe(
            filtered[["state","title","category","score","matched","ref_no","closing","link","method","time"]],
            use_container_width=True, hide_index=True,
            column_config={"link": st.column_config.LinkColumn("Link")}
        )
