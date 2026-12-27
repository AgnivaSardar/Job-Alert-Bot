"""
Automated Job Watcher for 400+ company career pages.
Uses Layer 0 (ats_cache.json), Layer 1 (20+ ATS JSON/XML/RSS APIs),
Layer 2 (JSON-LD JobPosting, Sitemap, tightened HTML), and Layer 3
(curl-cffi Chrome impersonation on 403/TLS + optional --discover-spa Playwright).
Logs structured diagnostics to logs/scan_failures.jsonl and logs/failure_summary.txt.
"""

import argparse
import asyncio
import csv
import hashlib
import html
import json
import os
import random
import re
import sys
import time
import urllib.parse
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import aiohttp
import openpyxl
from bs4 import BeautifulSoup
from curl_cffi.requests import AsyncSession as CurlAsyncSession

from failure_logger import (
    FailureLogger,
    classify_category,
    detect_js_shell,
    detect_waf_hint,
    extract_embedded_domains,
    extract_headers_hint,
    safe_snippet,
)

SHEET_XLSX_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1-0A6u7ZDZAqqDw41D79ZlG7ap0Dh6qrYWJp27VgQ0q4/export?format=xlsx"
)
SHEET_TAB_NAME = "All Companies"
SEEN_JOBS_FILE = Path("seen_jobs.json")
FAILED_URLS_FILE = Path("failed_urls.json")
ZERO_JOBS_FILE = Path("zero_jobs_urls.json")
ATS_CACHE_FILE = Path("ats_cache.json")
MANUAL_WATCHLIST_FILE = Path("manual_watchlist.json")
LOCAL_XLSX_FILE = Path("companies.xlsx")

LEVEL_RE = re.compile(
    r"\b(intern|internship|internships|apprentice|apprenticeship|co-?op|trainee|new grad|graduate|fresher)\b",
    re.IGNORECASE,
)
EXCLUDE_PHD = True
PHD_ONLY_RE = re.compile(r"(?i)(?<![a-z])(ph[\s.\-]*d|d\.?phil|doctoral|post[- ]?doc)(?![a-z])")

DOMAIN_RE = re.compile(
    r"\b(software|swe|sde|engineer|engineering|developer|backend|frontend|"
    r"full[- ]?stack|data|ml|ai|machine[- ]?learning|deep[- ]?learning|"
    r"applied\s+sciences?|research\s+science|research\s+intern|"
    r"sdet|sqa|qa|quality\s*assurance|cloudops|devsecops|mlops|aiops|"
    r"cyber[- ]?security|infosec|technology|ic\s*design|rtl|verilog|asic|soc|"
    r"design\s*validation|verification|silicon|firmware|embedded|robotics|"
    r"automation|systems|cloud|infrastructure|platform|quant|security|devops|"
    r"electronics|hardware|vlsi|fpga|eda|analog|mixed[- ]?signal|it|dt\s+intern)\b",
    re.IGNORECASE,
)
EXCLUDE_RE = re.compile(
    r"\b(marketing|sales|finance|cfo|legal|hr|recruiting|videography|content|"
    r"partnerships|growth|shoemaker|pupil|supply chain|operations|"
    r"senior|staff|principal|manager|director|talent acquisition|"
    r"hospitality|real estate|valuations|retail ops|ca industrial trainee|"
    r"non-tech|industrial design|techpub|"
    r"civil|mechanical|structural|road|highway|hvac|electrical maintenance|"
    r"chemical|metallurg|textile|survey|piping|video editor|graphic|field\s+service|"
    r"management\s+(?:train[a-z]*|tranin[a-z]*))\b",
    re.IGNORECASE,
)
GENERIC_NAV_LABELS = {
    "internships",
    "apprenticeship program",
    "student programs",
    "view all jobs",
}

INDIA_RE = re.compile(
    r"(?:\b(?:india|bengaluru|bangalore|hyderabad|pune|chennai|gurugram|gurgaon|"
    r"noida|delhi|ncr|mumbai|kolkata|ahmedabad|kochi|indore|jaipur|coimbatore|"
    r"thiruvananthapuram|trivandrum|chandigarh|nagpur|visakhapatnam|vadodara|"
    r"bhubaneswar|pallavaram|ambattur|sholinganallur|siruseri|kanchipuram|"
    r"hosur|mysuru|mysore|mangaluru|mangalore|trichy|madurai|vijayawada|"
    r"guntur|guwahati|surat|lucknow|patna|dehradun|mohali|panchkula|"
    r"faridabad|ghaziabad|greater noida|navi mumbai|thane|pimpri|chinchwad|"
    r"kalyani|durgapur)\b)",
    re.IGNORECASE,
)
COUNTRY_IN_RE = re.compile(r"\bIND\b")
REMOTE_RE = re.compile(r"\b(remote|worldwide|anywhere)\b", re.IGNORECASE)
NON_INDIA_REGION_RE = re.compile(
    r"\b(us|usa|united states|uk|united kingdom|canada|europe|emea|latam|eu|"
    r"germany|france|nice|villeneuve-loubet|new york|california|texas|"
    r"singapore|japan|australia|manila|taguig|philippines|"
    r"scotland|manchester|leeds|birmingham|london|bristol|atlanta|florida|"
    r"bay area|houston|minneapolis|nashville|san antonio|new orleans|"
    r"armenia|yerevan|bangkok|ireland|dublin|zurich|switzerland|"
    r"shanghai|beijing|shenzhen|taipei|taiwan|twn|lund|sweden|raanana|israel|"
    r"sophia antipolis|budapest|hungary|lviv|ukraine|malaysia|bayan lepas|"
    r"catania|italy|guadalajara|mex|mexico|palm bay|cambridge|sheffield|"
    r"slough|munich|grasbrunn|galway|seoul|korea|seattle|austin|boston|chicago|"
    r"north reading|bielefeld|stuttgart|friedrichshafen|schweinfurt|passau|"
    r"penang|kuala lumpur|costa rica|tijuana|milwaukee|cincinnati|detroit|"
    r"pittsburgh|phoenix|dallas|denver|charlotte|raleigh|san jose|san diego|"
    r"cupertino|santa clara|agoura|reading|bracknell|osaka|nagoya)\b",
    re.IGNORECASE,
)
LOCALE_PREFIX_RE = re.compile(r"^/(?:us/en|en-us|en_us|en-gb|global/en|en-in)/", re.I)
AGGREGATOR_HOSTS = {
    "remotera.ai", "qarera.com", "ycombinator.com", "nextleap.app",
    "cutshort.io", "superjobss.com", "praxy.me", "jobs.accel.com", "firstoffer.online",
}

KNOWN_WATCHLIST_REASONS = {
    "Ovelo Solutions": "wrong_sheet_url_olo_removed",
    "ThinkNovaa": "linkedin_999_non_scrapable",
    "PagarBook": "linkedin_999_non_scrapable",
    "Dream11": "linkedin_999_non_scrapable",
    "Meta": "http_400_meta_anti_bot",
    "MathWorks": "akamai_403_waf",
    "Infosys": "akamai_403_js_redirect",
    "Electronic Arts": "gr8people_403_waf",
    "Hasura": "freshteam_500_server_error",
    "Panasonic": "na_careers_404_dead",
    "UIDAI": "gov_portal_404_ssl",
    "Dumroo.ai": "zoho_board_disabled",
    "Jansoft Global": "zoho_board_disabled",
    "Selah Digital": "zoho_board_disabled",
    "Selah Digital Private Limited": "zoho_board_disabled",
    "Talent to Opportunity": "zoho_board_disabled",
    "INVIDI Technologies": "smartrecruiters_valid_empty",
    "Netflix": "eightfold_pcsx_disabled_no_public_api",
    "Vahan.ai": "marketing_or_press_links_only",
    "ShareChat": "marketing_or_press_links_only",
    "Intuit": "marketing_or_nav_links_only",
    "Adidas": "marketing_or_nav_links_only",
    "Akamai Technologies": "marketing_or_nav_links_only",
    "D. E. Shaw": "marketing_or_nav_links_only",
    "Dyson": "marketing_or_nav_links_only",
    "Microchip Technology": "marketing_or_nav_links_only",
    "Rambus": "marketing_or_nav_links_only",
    "Seagate": "marketing_or_nav_links_only",
    "Shell": "marketing_or_nav_links_only",
    "Siemens Gamesa": "marketing_or_nav_links_only",
    "Synchrony": "marketing_or_nav_links_only",
    "Tammina Infotech": "marketing_or_nav_links_only",
    "Tata Consultancy Services": "marketing_or_nav_links_only",
    "Zynga": "marketing_or_nav_links_only",
    "Informatica": "marketing_or_nav_links_only",
    "Seagate Technology": "marketing_or_nav_links_only",
    "Société Générale": "marketing_or_nav_links_only",
    "BNP Paribas": "marketing_or_nav_links_only",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}


STRONG_TECH_RE = re.compile(
    r"\b(sde|software|ml|ai|data\s*scien|backend|frontend|full[- ]?stack|"
    r"embedded|firmware|security|devops|cloudops|sdet|sqa|qa|asic|vlsi|"
    r"ic\s*design|robotics)\b",
    re.IGNORECASE,
)
ORG_SUFFIX_RE = re.compile(r",?\s*(?:amazon\s+)?(?:university\s+talent\s+acquisition|university\s+recruiting)\b", re.I)


BARE_INTERN_RE = re.compile(
    r"^(?:(?:college|external|technical|summer|winter)\s+)?"
    r"(?:intern|internship|apprentice|apprenticeship|intern/?\s*trainee)"
    r"(?:\s+(?:202\d|\([^)]*\)|[–-]\s*.*))?$",
    re.IGNORECASE,
)
JD_TECH_RE = re.compile(
    r"\b(software|python|java|c\+\+|react|cloud|backend|frontend|"
    r"data\s+science|machine\s+learning|devops|firmware|embedded|asic|vlsi|"
    r"soc|ece|iot|connectivity|"
    r"sql|linux|kubernetes|docker|typescript|javascript|golang|rust|semiconductor|rtl|verilog)\b",
    re.IGNORECASE,
)
JD_NON_TECH_RE = re.compile(
    r"\b(elevator|escalator|hvac|field\s+service|mechanic|plumbing|"
    r"construction\s+site|facility\s+maintenance|site\s+visits)\b",
    re.IGNORECASE,
)
JD_PHD_ONLY_RE = re.compile(
    r"(?i)(?:pursuing|enrolled\s+in|currently\s+in)\s+(?:a\s+)?ph[\s.\-]*d|ph[\s.\-]*d\.?\s+(?:candidate|student|only|required)"
)


def normalize_role_text(text: str) -> str:
    """Replace underscores, hyphens, and slashes with spaces so \\b word boundaries match."""
    return re.sub(r"[_\-/]+", " ", text).strip()


HOSPITALITY_CO_RE = re.compile(
    r"\b(marriott|hilton|hyatt|taj\s+hotels|oberoi|itc\s+hotels|ihcl|accor|intercontinental)\b",
    re.IGNORECASE,
)
HOSPITALITY_IT_RE = re.compile(
    r"\b(software|it|data|ai|ml|cloud|cyber|systems|developer|backend|frontend|devops|network|security|analytics|tech|technology)\b",
    re.IGNORECASE,
)


def clean_card_title(title: str, url: str = "") -> str:
    """Strip card badge noise (Virtual (Online), Fresher, trailing arrows) and duplicated category prefixes."""
    t = " ".join((title or "").split())
    if not ("nexviatechnologies.in" in url.lower() or t.endswith("→")):
        return t
    t = re.sub(r"\s*→\s*$", "", t)
    t = re.sub(r"\s+(?:Virtual\s*\(Online\)|Fresher|Full[- ]?time|Part[- ]?time|Remote\s*/\s*Hybrid)(?=$|\s)", "", t, flags=re.I)
    t = re.sub(r"\s{2,}", " ", t).strip()
    words = t.split()
    # Collapse duplicated prefix: e.g. 'AI / Machine Learning AI / Machine Learning Internship' -> 'AI / Machine Learning Internship'
    for split_i in range(1, len(words) // 2 + 1):
        pref = normalize_role_text(" ".join(words[:split_i])).lower()
        rest_head = normalize_role_text(" ".join(words[split_i : split_i * 2])).lower()
        if pref and pref == rest_head:
            t = " ".join(words[split_i:])
            break
    return t


def is_target_role(title: str, company: str = "") -> bool:
    cleaned = normalize_role_text(ORG_SUFFIX_RE.sub("", title))
    if not LEVEL_RE.search(cleaned):
        return False
    if company and HOSPITALITY_CO_RE.search(company) and not HOSPITALITY_IT_RE.search(cleaned):
        return False
    if EXCLUDE_RE.search(cleaned):
        # Allow strong explicit engineering titles even if an org suffix slipped through
        if STRONG_TECH_RE.search(cleaned) and not re.search(r"\b(marketing|sales|finance|cfo|legal|hr|graphic|content|civil|mechanical)\b", cleaned, re.I):
            return True
        return False
    return bool(DOMAIN_RE.search(cleaned))


NON_INDIA_URL_SLUG_RE = re.compile(r"(?:-(?:us|usa|uk|ny|nyc|eu|de|fr)\b|/us-en/|/united-states/)", re.I)


INDIA_CURRENCY_RE = re.compile(r"(?:\bINR\b|₹|\bLPA\b|\bPRIVATE LIMITED\b)", re.I)


def is_target_location(location: str, url: str, title: str = "", india_domiciled: bool = False) -> bool:
    """Strict allowlist: keep India or global Remote, plus Virtual/Remote on verified India-domiciled boards."""
    loc = location.strip()
    parsed_u = urllib.parse.urlparse(url)
    host_low = parsed_u.netloc.lower()
    stripped_path = LOCALE_PREFIX_RE.sub("/", parsed_u.path or "/")
    if NON_INDIA_URL_SLUG_RE.search(stripped_path):
        return False
    norm_url_path = normalize_role_text(stripped_path)
    if NON_INDIA_REGION_RE.search(norm_url_path) and not INDIA_RE.search(norm_url_path):
        return False
    combined = f"{loc} {stripped_path} {title}"
    if NON_INDIA_REGION_RE.search(title) and not INDIA_RE.search(combined):
        return False
    if INDIA_RE.search(combined) or COUNTRY_IN_RE.search(loc):
        return True
    if INDIA_CURRENCY_RE.search(combined) and not NON_INDIA_REGION_RE.search(combined):
        return True
    is_dom_in = india_domiciled or host_low.endswith(".in") or bool(INDIA_CURRENCY_RE.search(combined))
    if not loc:
        if (
            is_dom_in
            and "/job/remote/" not in url.lower()
            and not NON_INDIA_REGION_RE.search(combined)
            and (REMOTE_RE.search(title) or re.search(r"\bvirtual(?:\s*\(online\))?\b", title, re.I))
        ):
            return True
        return False
    if "/job/remote/" in url.lower():
        return False
    norm = re.sub(r"[\s\-_()]+", " ", loc.lower()).strip()
    if not NON_INDIA_REGION_RE.search(combined):
        if norm in {"remote", "worldwide", "anywhere", "global", "remote global", "remote worldwide"}:
            return True
        if is_dom_in and (
            norm in {"virtual", "virtual online", "online", "pan india", "work from home", "wfh"}
            or REMOTE_RE.search(loc)
            or re.search(r"\bvirtual(?:\s*\(online\))?\b", loc, re.I)
        ):
            return True
    return False


def make_job_id(title: str, url: str) -> str:
    """Hash normalized title + canonical URL (excluding company) to prevent shared-portal duplicates."""
    canonical = url.split("?")[0].rstrip("/").strip().lower()
    raw = f"{title.strip().lower()}|{canonical}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:16]


def load_companies_from_xlsx(xlsx_path: Path) -> List[Dict[str, str]]:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if SHEET_TAB_NAME not in wb.sheetnames:
        raise ValueError(f"Sheet '{SHEET_TAB_NAME}' not found in {xlsx_path}")
    ws = wb[SHEET_TAB_NAME]
    headers = [c.value for c in ws[1]]
    comp_idx = headers.index("Company") + 1
    url_idx = headers.index("Job search page") + 1
    low_idx = headers.index("Low CTC estimate (LPA)") + 1 if "Low CTC estimate (LPA)" in headers else None
    high_idx = headers.index("High CTC estimate (LPA)") + 1 if "High CTC estimate (LPA)" in headers else None

    companies: List[Dict[str, str]] = []
    for row in range(2, ws.max_row + 1):
        comp = ws.cell(row=row, column=comp_idx).value
        cell = ws.cell(row=row, column=url_idx)
        url = cell.hyperlink.target if cell.hyperlink else None
        if comp and url and url.startswith(("http://", "https://")):
            low = ws.cell(row=row, column=low_idx).value if low_idx else None
            high = ws.cell(row=row, column=high_idx).value if high_idx else None
            ctc = f"{low}-{high} LPA" if low and high else ""
            companies.append({"company": str(comp).strip(), "url": url.strip(), "ctc": ctc})
    return companies


async def download_sheet(session: aiohttp.ClientSession, dest: Path) -> bool:
    try:
        async with session.get(SHEET_XLSX_URL, timeout=aiohttp.ClientTimeout(total=30)) as resp:
            if resp.status == 200:
                data = await resp.read()
                if data[:2] == b"PK":
                    dest.write_bytes(data)
                    return True
                print("[WARN] Downloaded file is not a valid XLSX; using local fallback.")
    except Exception as exc:
        print(f"[WARN] Failed to download Google Sheet: {exc}; using local fallback.")
    return False


async def http_req(
    session: aiohttp.ClientSession,
    method: str,
    url: str,
    layer_name: str,
    layers_tried: List[Dict[str, Any]],
    **kwargs,
) -> Tuple[Optional[int], str, bytes, Dict[str, str], str]:
    """Execute aiohttp request with 429 retry and record layer telemetry."""
    t0 = time.monotonic()
    for attempt in range(2):
        try:
            async with session.request(method, url, **kwargs) as resp:
                body = await resp.read()
                ct = resp.headers.get("Content-Type", "")
                hdrs = extract_headers_hint(resp.headers)
                if resp.status == 429 and attempt == 0:
                    await asyncio.sleep(2)
                    continue
                layers_tried.append(
                    {
                        "layer": layer_name,
                        "status": resp.status,
                        "error_type": None if resp.status < 400 else f"HTTP_{resp.status}",
                        "error_msg": None if resp.status < 400 else safe_snippet(body, ct, 200),
                        "elapsed_ms": int((time.monotonic() - t0) * 1000),
                        "content_type": ct[:80],
                        "body_bytes": len(body),
                        "body_snippet": safe_snippet(body, ct, 250),
                    }
                )
                return resp.status, ct, body, hdrs, str(resp.url)
        except Exception as exc:
            layers_tried.append(
                {
                    "layer": layer_name,
                    "status": None,
                    "error_type": type(exc).__name__,
                    "error_msg": str(exc).replace("\n", " ")[:200],
                    "elapsed_ms": int((time.monotonic() - t0) * 1000),
                    "content_type": "",
                    "body_bytes": 0,
                    "body_snippet": "",
                }
            )
            return None, "", b"", {}, url
    return None, "", b"", {}, url


# --- Layer 1: ATS Handlers ---
async def fetch_greenhouse(session, url, layers_tried):
    parsed = urllib.parse.urlparse(url)
    qs = urllib.parse.parse_qs(parsed.query)
    if "embed/job_board" in parsed.path and "for" in qs:
        slug = qs["for"][0]
    else:
        parts = [p for p in parsed.path.split("/") if p]
        slug = parts[0] if parts else ""
    if not slug:
        return [], "Missing Greenhouse slug"
    api_url = f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs"
    st, _, body, _, _ = await http_req(
        session, "GET", api_url, "ats_greenhouse", layers_tried, timeout=aiohttp.ClientTimeout(total=15)
    )
    if st != 200:
        return [], f"HTTP {st}"
    data = json.loads(body)
    return [
        {
            "title": j.get("title", "").strip(),
            "url": j.get("absolute_url", url),
            "location": j.get("location", {}).get("name", ""),
        }
        for j in data.get("jobs", [])
    ], ""


async def fetch_lever(session, url, layers_tried):
    parsed = urllib.parse.urlparse(url)
    parts = [p for p in parsed.path.split("/") if p]
    if not parts:
        return [], "Missing Lever slug"
    host = "api.eu.lever.co" if ".eu." in parsed.netloc else "api.lever.co"
    api_url = f"https://{host}/v0/postings/{parts[0]}?mode=json"
    st, _, body, _, _ = await http_req(
        session, "GET", api_url, "ats_lever", layers_tried, timeout=aiohttp.ClientTimeout(total=20)
    )
    if st is None:
        await asyncio.sleep(2.0)
        st, _, body, _, _ = await http_req(
            session, "GET", api_url, "ats_lever", layers_tried, timeout=aiohttp.ClientTimeout(total=25)
        )
    if st != 200:
        return [], f"HTTP {st}"
    data = json.loads(body)
    if not isinstance(data, list):
        return [], "Unexpected Lever JSON"
    return [
        {
            "title": j.get("text", "").strip(),
            "url": j.get("hostedUrl", url),
            "location": j.get("categories", {}).get("location", ""),
        }
        for j in data
    ], ""


async def fetch_ashby(session, url, layers_tried):
    parts = [p for p in urllib.parse.urlparse(url).path.split("/") if p]
    if not parts:
        return [], "Missing Ashby slug"
    api_url = f"https://api.ashbyhq.com/posting-api/job-board/{parts[0]}"
    st, _, body, _, _ = await http_req(
        session, "GET", api_url, "ats_ashby", layers_tried, timeout=aiohttp.ClientTimeout(total=15)
    )
    if st != 200:
        return [], f"HTTP {st}"
    data = json.loads(body)
    return [
        {"title": j.get("title", "").strip(), "url": j.get("jobUrl", url), "location": j.get("location", "")}
        for j in data.get("jobs", [])
    ], ""


WORKDAY_SEM = asyncio.Semaphore(8)
WORKDAY_CLUSTER_SEMS: Dict[str, asyncio.Semaphore] = {}
WORKDAY_CF_STREAK = 0
WORKDAY_BREAKER_TRIPPED = False


def get_workday_cluster_sem(host: str) -> asyncio.Semaphore:
    """Rate-limit concurrency per wdN cluster host group (max 3 concurrent to prevent 429s)."""
    m = re.search(r"\.(wd\d+)\.", host, re.I)
    cluster = m.group(1).lower() if m else "default"
    sem = WORKDAY_CLUSTER_SEMS.get(cluster)
    if sem is None:
        sem = asyncio.Semaphore(3)
        WORKDAY_CLUSTER_SEMS[cluster] = sem
    return sem


WORKDAY_QUERIES = [
    "", "intern", "apprentice", "trainee", "coop", "graduate", "fresher",
]


async def fetch_workday(
    curl_session: CurlAsyncSession, url: str, layers_tried: List[Dict[str, Any]], meta: Dict[str, Any]
) -> Tuple[List[Dict[str, str]], str]:
    """Deep uncapped Workday CXS fetcher with India facet detection & full keyword pagination."""
    global WORKDAY_CF_STREAK, WORKDAY_BREAKER_TRIPPED
    if WORKDAY_BREAKER_TRIPPED:
        meta["stop_reason"] = "bot_blocked"
        return [], "Workday cf-mitigated circuit breaker tripped"

    m = re.search(
        r"https?://([^/]+\.myworkdayjobs\.com)(?:/[a-z]{2}-[A-Z]{2})?/([^/?#]+)", url, re.I
    )
    if not m:
        meta["stop_reason"] = "truncated_by_error"
        return [], f"Unrecognized Workday URL: {url}"
    host, site = m.group(1), m.group(2)
    tenant = host.split(".")[0]
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    api_url = f"https://{host}/wday/cxs/{tenant}/{site}/jobs"

    seen_paths = set()
    jobs: List[Dict[str, str]] = []
    pages_fetched = 0
    detail_fetches = 0
    api_total_reported = None
    facets_india_applied = False
    queries_run: List[str] = []

    async with WORKDAY_SEM, get_workday_cluster_sem(host):
        t_board_start = time.monotonic()
        t0 = time.monotonic()
        board_home_url = f"https://{host}/{site}"
        warmed = False

        async def wd_post_retry(payload: Dict[str, Any], timeout_s: int = 30):
            nonlocal warmed
            last_exc = None
            last_resp = None
            backoffs = (3.0, 8.0, 18.0)
            for attempt in range(4):
                await asyncio.sleep(random.uniform(0.15, 0.35))
                try:
                    resp_obj = await curl_session.post(api_url, json=payload, headers=hdrs, timeout=timeout_s)
                    last_resp = resp_obj
                    ct_low = resp_obj.headers.get("content-type", "").lower()
                    cf_m = resp_obj.headers.get("cf-mitigated", "").lower()
                    is_challenge = (
                        resp_obj.status_code in (429, 502, 503)
                        or "challenge" in cf_m
                        or ("text/html" in ct_low and resp_obj.status_code != 200)
                        or (b'<path id="path0"' in resp_obj.content[:4096])
                    )
                    if is_challenge and attempt < 3:
                        await asyncio.sleep(backoffs[attempt] + random.uniform(0.2, 1.0))
                        if not warmed:
                            warmed = True
                            try:
                                await curl_session.get(board_home_url, timeout=15)
                            except Exception:
                                pass
                        continue
                    return resp_obj
                except Exception as exc:
                    last_exc = exc
                    msg = str(exc).lower()
                    if attempt < 3 and any(k in msg for k in ("timed out", "timeout", "resolving", "reset", "connection")):
                        await asyncio.sleep(backoffs[attempt])
                        continue
                    raise
            if last_resp is not None:
                return last_resp
            raise last_exc  # pragma: no cover

        try:
            # Page 1 of "" to inspect facets & total
            await asyncio.sleep(0.1)
            t0 = time.monotonic()
            resp = await wd_post_retry({"appliedFacets": {}, "limit": 20, "offset": 0, "searchText": ""})
            if resp.status_code == 422 and "-" in tenant:
                tenant = tenant.replace("-", "_")
                api_url = f"https://{host}/wday/cxs/{tenant}/{site}/jobs"
                resp = await wd_post_retry({"appliedFacets": {}, "limit": 20, "offset": 0, "searchText": ""})

            cf_mit = resp.headers.get("cf-mitigated", "")
            c_body = resp.content
            layers_tried.append({
                "layer": "ats_workday", "method": "POST", "url": api_url,
                "status": resp.status_code, "error_type": None if resp.status_code == 200 else f"HTTP_{resp.status_code}",
                "error_msg": cf_mit or (None if resp.status_code == 200 else safe_snippet(c_body, "json", 200)),
                "elapsed_ms": int((time.monotonic() - t0) * 1000),
                "content_type": resp.headers.get("content-type", "")[:80],
                "body_bytes": len(c_body), "body_snippet": safe_snippet(c_body, "json", 250),
            })
            if "challenge" in cf_mit.lower():
                WORKDAY_CF_STREAK += 1
                if WORKDAY_CF_STREAK > 5:
                    WORKDAY_BREAKER_TRIPPED = True
                meta["stop_reason"] = "bot_blocked"
                return [], f"HTTP {resp.status_code} (cf-mitigated: {cf_mit})"
            if resp.status_code != 200:
                meta["stop_reason"] = "error" if not jobs else "truncated_by_error"
                return [], f"HTTP {resp.status_code}"

            WORKDAY_CF_STREAK = 0
            pages_fetched += 1
            data0 = json.loads(c_body)
            api_total_reported = data0.get("total", 0)

            # Check for India country facet (case-insensitive Country / CF_*_Country_*, never city 'locations')
            india_facets: Dict[str, List[str]] = {}
            for fac in data0.get("facets", []):
                f_param = str(fac.get("facetParameter") or "")
                sub_facets = fac.get("values", []) if f_param == "locationMainGroup" else [fac]
                for sf in sub_facets:
                    sf_param = str(sf.get("facetParameter") or "")
                    sf_low = sf_param.lower()
                    if sf_low not in ("locationcountry", "country", "locationhierarchy1", "location_country", "country_and_jurisdiction") and "country" not in sf_low:
                        continue
                    for val in sf.get("values", []):
                        if str(val.get("descriptor", "")).strip().lower() == "india":
                            india_facets = {sf_param: [val["id"]]}
                            facets_india_applied = True
                            break
                    if india_facets:
                        break
                if india_facets:
                    break

            def ingest_postings(postings):
                for j in postings:
                    ext_path = j.get("externalPath", "")
                    key = ext_path or j.get("title", "")
                    if key in seen_paths:
                        continue
                    seen_paths.add(key)
                    jobs.append({
                        "title": j.get("title", "").strip(),
                        "url": f"https://{host}/{site}{ext_path}" if ext_path else url,
                        "location": j.get("locationsText", "").strip(),
                        "_ext_path": ext_path,
                    })

            keep_india_facet_for_kw = False
            # If India country facet applied, fetch page 1 with facet to get accurate faceted_total
            if facets_india_applied:
                try:
                    r_fac = await wd_post_retry({"appliedFacets": india_facets, "limit": 20, "offset": 0, "searchText": ""}, timeout_s=20)
                    pages_fetched += 1
                    if r_fac.status_code == 200 and r_fac.content:
                        dfac = json.loads(r_fac.content)
                        fac_tot = dfac.get("total", 0)
                        if 0 < fac_tot < (api_total_reported or 999999):
                            api_total_reported = fac_tot
                            ingest_postings(dfac.get("jobPostings", []))
                            run_list = [""]
                        else:
                            # E.g. Accenture has >2000 India jobs; keep india_facets for keyword sweeps
                            facets_india_applied = False
                            keep_india_facet_for_kw = True
                    else:
                        facets_india_applied = False
                except Exception:
                    facets_india_applied = False

            if not facets_india_applied:
                ingest_postings(data0.get("jobPostings", []))
                run_list = [""] if (api_total_reported or 0) < 2000 else WORKDAY_QUERIES[1:]

            timed_out = False
            for kw in run_list:
                if timed_out:
                    break
                queries_run.append(kw or "<empty>")
                applied = india_facets if (facets_india_applied or (keep_india_facet_for_kw and kw)) else {}
                offset = 20 if kw == "" else 0
                kw_total = (api_total_reported or 0) if kw == "" else 0
                if kw == "" and kw_total and offset >= kw_total:
                    continue

                search_kw = kw
                if offset == 0:
                    if time.monotonic() - t_board_start > 180:
                        timed_out = True
                        meta["stop_reason"] = "timeout"
                        break
                    await asyncio.sleep(0.05)
                    rp0 = await wd_post_retry({"appliedFacets": applied, "limit": 20, "offset": 0, "searchText": search_kw}, timeout_s=15)
                    pages_fetched += 1
                    if rp0.status_code != 200:
                        continue
                    pdata0 = json.loads(rp0.content)
                    postings0 = pdata0.get("jobPostings", [])
                    if not postings0:
                        continue
                    kw_total = pdata0.get("total") or kw_total
                    if not applied and search_kw and kw_total > 1500:
                        search_kw = f"{kw} india"
                        queries_run[-1] = search_kw
                        await asyncio.sleep(0.05)
                        rp_in = await wd_post_retry({"appliedFacets": applied, "limit": 20, "offset": 0, "searchText": search_kw}, timeout_s=15)
                        pages_fetched += 1
                        if rp_in.status_code != 200:
                            continue
                        pdata_in = json.loads(rp_in.content)
                        postings_in = pdata_in.get("jobPostings", [])
                        if not postings_in:
                            continue
                        ingest_postings(postings_in)
                        kw_total = pdata_in.get("total") or len(postings_in)
                    elif applied and search_kw and kw_total > 400:
                        if search_kw == "intern":
                            for sub_kw in ("internship", "summer intern"):
                                queries_run.append(sub_kw)
                                await asyncio.sleep(0.05)
                                r_sub = await wd_post_retry({"appliedFacets": applied, "limit": 20, "offset": 0, "searchText": sub_kw}, timeout_s=15)
                                pages_fetched += 1
                                if r_sub.status_code != 200:
                                    continue
                                p_sub = json.loads(r_sub.content)
                                sub_postings = p_sub.get("jobPostings", [])
                                if not sub_postings:
                                    continue
                                ingest_postings(sub_postings)
                                sub_tot = p_sub.get("total") or len(sub_postings)
                                if sub_tot > 20 and sub_tot <= 400:
                                    for off in range(20, sub_tot, 20):
                                        if time.monotonic() - t_board_start > 180:
                                            timed_out = True
                                            meta["stop_reason"] = "timeout"
                                            break
                                        await asyncio.sleep(0.05)
                                        rs2 = await wd_post_retry({"appliedFacets": applied, "limit": 20, "offset": off, "searchText": sub_kw}, timeout_s=15)
                                        pages_fetched += 1
                                        if rs2.status_code == 200:
                                            ingest_postings(json.loads(rs2.content).get("jobPostings", []))
                        continue
                    else:
                        ingest_postings(postings0)
                    offset = 20
                    if kw_total and offset >= kw_total:
                        continue

                if kw_total and kw_total > offset:
                    all_offsets = list(range(offset, kw_total, 20))
                    batch_sz = 1 if ".wd5." in host.lower() else 2
                    for bi in range(0, len(all_offsets), batch_sz):
                        if time.monotonic() - t_board_start > 180:
                            timed_out = True
                            meta["stop_reason"] = "timeout"
                            break
                        batch_offs = all_offsets[bi : bi + batch_sz]
                        await asyncio.sleep(0.08 if batch_sz == 1 else 0.05)
                        resps = await asyncio.gather(
                            *(
                                wd_post_retry({"appliedFacets": applied, "limit": 20, "offset": off, "searchText": search_kw}, timeout_s=15)
                                for off in batch_offs
                            ),
                            return_exceptions=True,
                        )
                        pages_fetched += len(batch_offs)
                        stop_kw = False
                        for r_item in resps:
                            if isinstance(r_item, Exception):
                                continue
                            rst = getattr(r_item, "status_code", 0)
                            if rst == 429:
                                layers_tried.append({
                                    "layer": "ats_workday", "method": "POST", "url": api_url,
                                    "status": 429, "error_type": "HTTP_429", "error_msg": "Pagination 429 after retry",
                                    "elapsed_ms": int((time.monotonic() - t_board_start) * 1000),
                                    "content_type": "", "body_bytes": len(getattr(r_item, "content", b"")), "body_snippet": "",
                                })
                                meta["stop_reason"] = "rate_limited"
                                stop_kw = True
                                continue
                            if rst != 200:
                                continue
                            pdata = json.loads(r_item.content)
                            postings = pdata.get("jobPostings", [])
                            if not postings:
                                stop_kw = True
                                continue
                            ingest_postings(postings)
                        if stop_kw:
                            break
                else:
                    while True:
                        if time.monotonic() - t_board_start > 180:
                            timed_out = True
                            meta["stop_reason"] = "timeout"
                            break
                        await asyncio.sleep(0.08)
                        rp = await wd_post_retry({"appliedFacets": applied, "limit": 20, "offset": offset, "searchText": search_kw}, timeout_s=15)
                        pages_fetched += 1
                        if rp.status_code != 200:
                            break
                        pdata = json.loads(rp.content)
                        postings = pdata.get("jobPostings", [])
                        if not postings:
                            break
                        ingest_postings(postings)
                        offset += 20
                        if kw_total and offset >= kw_total:
                            break

            non_india_wd_path_re = re.compile(
                r"\b(warsaw|zurich|jakarta|tokyo|paris|berlin|munich|dublin|madrid|barcelona|"
                r"amsterdam|brussels|milan|rome|sydney|melbourne|toronto|vancouver|montreal|"
                r"mexico|sao\s*paulo|singapore|kuala\s*lumpur|bangkok|manila|hong\s*kong|"
                r"seoul|taipei|beijing|shanghai|austin|seattle|chicago|boston|atlanta|"
                r"dallas|denver|phoenix|charlotte|miami|san\s*jose|san\s*francisco|"
                r"los\s*angeles|washington|new\s*york|london|uk|usa|united\s+states|"
                r"germany|france|japan|canada|australia|netherlands|ireland|poland|"
                r"switzerland|indonesia|spain|italy|brazil|china|korea|taiwan|malaysia)\b",
                re.I,
            )

            # Detail GET for title-matched jobs with blank/vague/unqualified Remote OR bare India titles
            for j in jobs:
                loc = j["location"]
                ext_path = j.pop("_ext_path", "")
                norm_title = normalize_role_text(j["title"])
                norm_ep = normalize_role_text(ext_path)
                skip_non_in = bool(non_india_wd_path_re.search(norm_ep) and not INDIA_RE.search(norm_ep))
                vague_loc = (not loc) or bool(re.search(r"\b(?:\d+|multiple)\s+locations?\b", loc, re.I)) or (
                    ("remote" in loc.lower() or "/job/remote/" in j["url"].lower()) and not INDIA_RE.search(loc)
                )
                is_bare_india = bool(
                    BARE_INTERN_RE.match(norm_title)
                    and (INDIA_RE.search(loc) or COUNTRY_IN_RE.search(loc) or INDIA_RE.search(j["url"]))
                )
                if is_bare_india and JD_TECH_RE.search(j["url"]):
                    j["_bare_tech_ok"] = True
                need_detail = (not skip_non_in) and (
                    (is_target_role(j["title"]) and vague_loc) or (is_bare_india and not j.get("_bare_tech_ok"))
                )
                if need_detail and ext_path and detail_fetches < 15:
                    detail_fetches += 1
                    d_url = f"https://{host}/wday/cxs/{tenant}/{site}{ext_path}"
                    try:
                        d_resp = None
                        for d_try in range(3):
                            await asyncio.sleep(random.uniform(0.1, 0.25))
                            try:
                                d_resp = await curl_session.get(d_url, headers={"Accept": "application/json"}, timeout=15)
                                if d_resp.status_code in (429, 502, 503) and d_try < 2:
                                    await asyncio.sleep(2.0 if d_try == 0 else 5.0)
                                    continue
                                break
                            except Exception as dexc:
                                if d_try < 2 and any(k in str(dexc).lower() for k in ("timed out", "timeout", "resolving", "reset", "connection")):
                                    await asyncio.sleep(2.0 if d_try == 0 else 5.0)
                                    continue
                                raise
                        if d_resp is not None and d_resp.status_code == 200 and d_resp.content:
                            info = json.loads(d_resp.content).get("jobPostingInfo", {})
                            parts = [info.get("location", "")] + info.get("additionalLocations", [])
                            country = info.get("country", {}).get("descriptor", "")
                            if country:
                                parts.append(country)
                            resolved_loc = ", ".join(p for p in parts if p)
                            if resolved_loc:
                                j["location"] = resolved_loc
                            desc = BeautifulSoup(info.get("jobDescription", "") or "", "html.parser").get_text(" ", strip=True)
                            if is_bare_india and JD_TECH_RE.search(desc) and not JD_PHD_ONLY_RE.search(desc) and not JD_NON_TECH_RE.search(desc):
                                j["_bare_tech_ok"] = True
                    except Exception:
                        pass

            stop_st = "timeout" if timed_out else (
                "truncated_by_cap" if (facets_india_applied and len(jobs) < (api_total_reported or 0)) else "exhausted"
            )
            meta.update({
                "queries_run": queries_run,
                "facets_india_applied": facets_india_applied or keep_india_facet_for_kw,
                "api_total_reported": api_total_reported,
                "pages_fetched": pages_fetched,
                "detail_fetches_made": detail_fetches,
                "stop_reason": stop_st,
            })
            return jobs, ""
        except Exception as exc:
            meta.update({"pages_fetched": pages_fetched, "stop_reason": "timeout" if "timeout" in type(exc).__name__.lower() else "truncated_by_error"})
            layers_tried.append({
                "layer": "ats_workday", "method": "POST", "url": api_url,
                "status": None, "error_type": type(exc).__name__,
                "error_msg": str(exc).replace("\n", " ")[:200],
                "elapsed_ms": int((time.monotonic() - t0) * 1000),
                "content_type": "", "body_bytes": 0, "body_snippet": "",
            })
            return jobs, f"{type(exc).__name__}: {exc}"


async def fetch_oraclecloud(session, url, layers_tried, meta: Optional[Dict[str, Any]] = None):
    """Fetch ALL jobs from Oracle Cloud HCM recruitingCEJobRequisitions (with India locationId/keyword scoping when TotalJobsCount > 1500)."""
    parsed = urllib.parse.urlparse(url)
    host = parsed.netloc
    m_site = re.search(r"/sites/([^/?#]+)", parsed.path, re.I)
    if not m_site:
        return [], "No Oracle siteNumber in URL"
    site = m_site.group(1)
    jobs: List[Dict[str, str]] = []
    seen_rids = set()
    pages = 0
    total_results = None
    facets_india_applied = False
    queries_run: List[str] = []

    def add_reqs(reqs: List[Dict[str, Any]]) -> int:
        added = 0
        for r in reqs:
            rid = str(r.get("Id", "") or "")
            key = rid or f"{r.get('Title', '')}|{r.get('PrimaryLocation', '')}"
            if key in seen_rids:
                continue
            seen_rids.add(key)
            added += 1
            title = str(r.get("Title", "")).strip()
            loc = str(r.get("PrimaryLocation", "")).strip()
            sec = [s.get("Name", "") for s in r.get("secondaryLocations", []) if isinstance(s, dict)]
            full_loc = ", ".join(filter(None, [loc] + sec))
            job_url = f"https://{host}/hcmUI/CandidateExperience/en/sites/{site}/job/{rid}" if rid else url
            jobs.append({"title": title, "url": job_url, "location": full_loc, "_rid": rid})
        return added

    async def oracle_get(finder_str: str):
        api_url = (
            f"https://{host}/hcmRestApi/resources/latest/recruitingCEJobRequisitions"
            f"?onlyData=true&finder={finder_str}&expand=requisitionList.secondaryLocations"
        )
        st, _, body, _, _ = await http_req(
            session, "GET", api_url, "ats_oraclecloud", layers_tried, headers={"Accept": "application/json"}, timeout=aiohttp.ClientTimeout(total=20)
        )
        if st in (429, 502, 503, None):
            for retry_wait in (2.0, 5.0):
                await asyncio.sleep(retry_wait)
                st, _, body, _, _ = await http_req(
                    session, "GET", api_url, "ats_oraclecloud", layers_tried, headers={"Accept": "application/json"}, timeout=aiohttp.ClientTimeout(total=25)
                )
                if st not in (429, 502, 503, None):
                    break
        return st, body

    async def paginate_finder(base_finder: str, max_pages: int = 40) -> Optional[int]:
        nonlocal pages
        off = 0
        f_total = None
        for _ in range(max_pages):
            st, body = await oracle_get(f"{base_finder},limit=100,offset={off},sortBy=POSTING_DATES_DESC")
            if st != 200 or not body:
                break
            pages += 1
            items = json.loads(body).get("items", [])
            if not items:
                break
            if f_total is None:
                f_total = items[0].get("TotalJobsCount")
            reqs = items[0].get("requisitionList", []) or []
            if not reqs:
                break
            add_reqs(reqs)
            off += 100
            if len(reqs) < 100 or (f_total is not None and off >= f_total):
                break
        return f_total

    st0, body0 = await oracle_get(f"findReqs;siteNumber={site},limit=100,offset=0,sortBy=POSTING_DATES_DESC")
    if st0 != 200 or not body0:
        if meta is not None:
            meta["pages_fetched"] = pages
            meta["stop_reason"] = "error"
        return [], f"HTTP {st0}"

    pages += 1
    data0 = json.loads(body0)
    items0 = data0.get("items", [])
    it0 = items0[0] if items0 else {}
    total_results = it0.get("TotalJobsCount")
    reqs0 = it0.get("requisitionList", []) or []

    if total_results is not None and total_results > 1500:
        india_loc_id = None
        india_loc_count = None
        for lf in it0.get("locationsFacet") or []:
            if isinstance(lf, dict) and str(lf.get("Name", "")).strip().lower() == "india":
                india_loc_id = lf.get("Id")
                india_loc_count = lf.get("TotalCount")
                break
        if india_loc_id:
            facets_india_applied = True
            queries_run.append(f"locationId={india_loc_id}")
            loc_tot = await paginate_finder(f"findReqs;siteNumber={site},locationId={india_loc_id}")
            if loc_tot is not None:
                total_results = loc_tot
            elif india_loc_count is not None:
                total_results = india_loc_count
        else:
            # No India locationsFacet (e.g. Kroger 9,824); retain page 1 and run scoped keyword sweeps
            add_reqs(reqs0)
            for kw in ("India", "intern", "apprentice", "graduate"):
                queries_run.append(f"keyword={kw}")
                await paginate_finder(f"findReqs;siteNumber={site},keyword={urllib.parse.quote(kw)}", max_pages=15)
    else:
        queries_run.append("<all>")
        add_reqs(reqs0)
        offset = 100
        while reqs0 and len(reqs0) >= 100 and (total_results is None or offset < total_results):
            stp, bodyp = await oracle_get(f"findReqs;siteNumber={site},limit=100,offset={offset},sortBy=POSTING_DATES_DESC")
            if stp != 200 or not bodyp:
                break
            pages += 1
            itemsp = json.loads(bodyp).get("items", [])
            reqsp = itemsp[0].get("requisitionList", []) if itemsp else []
            if not reqsp:
                break
            add_reqs(reqsp)
            offset += 100
            if len(reqsp) < 100:
                break

    if not jobs:
        if meta is not None:
            meta["pages_fetched"] = pages
            meta["api_total_reported"] = total_results
            meta["facets_india_applied"] = facets_india_applied
            meta["queries_run"] = queries_run
        return [], ""

    detail_fetches = 0
    for j in jobs:
        rid = j.pop("_rid", "")
        norm_title = normalize_role_text(j["title"])
        loc = j["location"]
        if (
            rid
            and detail_fetches < 15
            and BARE_INTERN_RE.match(norm_title)
            and (INDIA_RE.search(loc) or COUNTRY_IN_RE.search(loc))
        ):
            detail_fetches += 1
            d_url = (
                f"https://{host}/hcmRestApi/resources/latest/recruitingCEJobRequisitionDetails"
                f"?expand=all&onlyData=true&finder=ById;Id=%22{urllib.parse.quote(rid)}%22,siteNumber={site}"
            )
            dst, _, dbody, _, _ = await http_req(
                session, "GET", d_url, "ats_oraclecloud_detail", layers_tried,
                headers={"Accept": "application/json"}, timeout=aiohttp.ClientTimeout(total=12)
            )
            if dst == 200 and dbody:
                try:
                    ditems = json.loads(dbody).get("items", [])
                    if ditems:
                        desc_html = ditems[0].get("ExternalDescriptionStr") or ditems[0].get("InternalDescriptionStr") or ""
                        desc = BeautifulSoup(desc_html, "html.parser").get_text(" ", strip=True)
                        if JD_TECH_RE.search(desc) and not JD_PHD_ONLY_RE.search(desc) and not JD_NON_TECH_RE.search(desc):
                            j["_bare_tech_ok"] = True
                except Exception:
                    pass
    if meta is not None:
        meta["pages_fetched"] = pages
        meta["api_total_reported"] = total_results
        meta["detail_fetches_made"] = detail_fetches
        meta["facets_india_applied"] = facets_india_applied
        meta["queries_run"] = queries_run
    return jobs, ""


async def fetch_eightfold(session, url, layers_tried, meta: Optional[Dict[str, Any]] = None):
    """Fetch India intern/apprentice/graduate jobs from Eightfold pcsx/search or apply/v2/jobs."""
    parsed = urllib.parse.urlparse(url)
    host = parsed.netloc
    qs = urllib.parse.parse_qs(parsed.query)
    parts = host.split(".")
    if host.endswith(".eightfold.ai"):
        tenant = parts[0]
        base_domain = "st.com" if tenant == "stmicroelectronics" else f"{tenant}.com"
    elif "netflix.net" in host:
        base_domain = "netflix.com"
    else:
        base_domain = ".".join(parts[-2:]) if len(parts) >= 2 else host
    domain = qs.get("domain", [base_domain])[0]
    jobs = []
    seen_urls = set()
    use_v2 = False
    pages = 0
    max_total = None

    for kw in ("", "intern", "apprentice", "trainee", "graduate", "fresher"):
        start = 0
        while True:
            endpoint = "/api/apply/v2/jobs" if use_v2 else "/api/pcsx/search"
            api_url = (
                f"https://{host}{endpoint}?domain={urllib.parse.quote(domain)}"
                f"&query={kw}&location=India&start={start}"
            )
            st, _, body, _, _ = await http_req(
                session, "GET", api_url, "ats_eightfold", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15)
            )
            pages += 1
            if st in (429, 502, 503):
                for retry_wait in (2.0, 5.0):
                    await asyncio.sleep(retry_wait)
                    st, _, body, _, _ = await http_req(
                        session, "GET", api_url, "ats_eightfold", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15)
                    )
                    pages += 1
                    if st not in (429, 502, 503):
                        break
            if st == 403 and not use_v2:
                use_v2 = True
                api_url = (
                    f"https://{host}/api/apply/v2/jobs?domain={urllib.parse.quote(domain)}"
                    f"&query={kw}&location=India&start={start}"
                )
                st, _, body, _, _ = await http_req(
                    session, "GET", api_url, "ats_eightfold_v2", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15)
                )
                pages += 1
            if st != 200:
                if start == 0 and kw == "" and not jobs:
                    if meta is not None:
                        meta["pages_fetched"] = pages
                        meta["api_total_reported"] = max_total
                    return [], f"HTTP {st}"
                break
            raw_d = json.loads(body)
            data = raw_d.get("data") if isinstance(raw_d.get("data"), dict) else raw_d
            cnt = data.get("count")
            if isinstance(cnt, int) and (max_total is None or cnt > max_total):
                max_total = cnt
            positions = data.get("positions", [])
            if not positions:
                break
            for p in positions:
                raw_pu = p.get("positionUrl") or p.get("canonicalPositionUrl") or (f"/careers/job/{p['id']}" if p.get("id") else "")
                pos_url = urllib.parse.urljoin(f"https://{host}", str(raw_pu))
                if pos_url in seen_urls:
                    continue
                seen_urls.add(pos_url)
                locs = p.get("locations") or ([p["location"]] if p.get("location") else [])
                loc_str = ", ".join(str(x) for x in locs if x) if isinstance(locs, list) else str(locs)
                jobs.append({"title": str(p.get("name", "")).strip(), "url": pos_url, "location": loc_str or "India"})
            start += 10
            total_ef = data.get("count") or 0
            if len(positions) < 10 or (total_ef and start >= total_ef) or start >= 300:
                break
    if meta is not None:
        meta["pages_fetched"] = pages
        meta["api_total_reported"] = max_total
    return jobs, ""


def format_keka_locations(raw_locs: Any) -> str:
    """Format Keka jobLocations dicts/lists into clean human-readable strings."""
    if isinstance(raw_locs, list):
        parts = []
        for item in raw_locs:
            if isinstance(item, dict):
                segs = []
                for k in ("city", "state", "countryName", "name"):
                    v = str(item.get(k) or "").strip()
                    if v and v not in segs:
                        segs.append(v)
                if segs:
                    parts.append(", ".join(segs[:3]))
            elif item:
                parts.append(str(item).strip())
        return " | ".join(parts)
    if isinstance(raw_locs, dict):
        return format_keka_locations([raw_locs])
    return str(raw_locs or "").strip()


async def fetch_keka(session, url, layers_tried):
    """Fetch jobs from Keka active embedjobs JSON endpoint."""
    parsed = urllib.parse.urlparse(url)
    host = parsed.netloc
    m_uuid = re.search(r"([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})", url, re.I)
    uuid = m_uuid.group(1) if m_uuid else ""
    if not uuid:
        st, _, body, _, _ = await http_req(
            session, "GET", url, "ats_keka_html", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15)
        )
        if st == 200:
            m2 = re.search(r"embedjobs/js/([0-9a-f-]{36})", body.decode("utf-8", "ignore"), re.I)
            if m2:
                uuid = m2.group(1)
    if not uuid:
        return [], "Missing Keka portal UUID"
    api_url = f"https://{host}/careers/api/embedjobs/default/active/{uuid}"
    st, _, body, _, _ = await http_req(
        session, "GET", api_url, "ats_keka", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15)
    )
    if st in (429, None):
        await asyncio.sleep(2.0)
        st, _, body, _, _ = await http_req(
            session, "GET", api_url, "ats_keka", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=20)
        )
    if st != 200:
        return [], f"HTTP {st}"
    data = json.loads(body)
    items = data if isinstance(data, list) else data.get("jobs", [])
    parsed_jobs = [
        {
            "title": str(j.get("title", "")).strip(),
            "url": f"https://{host}/careers/jobdetails/{j.get('id', '')}" if j.get("id") else url,
            "location": format_keka_locations(j.get("jobLocations") or j.get("location") or ""),
        }
        for j in items if isinstance(j, dict)
    ]
    non_empty_locs = [j["location"] for j in parsed_jobs if j["location"].strip()]
    if non_empty_locs:
        india_cnt = sum(1 for l in non_empty_locs if INDIA_RE.search(l))
        if india_cnt / len(non_empty_locs) >= 0.8:
            for j in parsed_jobs:
                if not j["location"].strip():
                    j["location"] = "India"
    return parsed_jobs, ""


async def fetch_zohorecruit(session, url, layers_tried):
    """Fetch jobs from Zoho Recruit RSS or embedded Careers JSON."""
    host = urllib.parse.urlparse(url).netloc
    rss_url = f"https://{host}/jobs/Careers/rss"
    st, _, body, _, _ = await http_req(
        session, "GET", rss_url, "ats_zohorecruit", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15)
    )
    if st == 200 and b"<item>" in body:
        root = ET.fromstring(body)
        return [
            {
                "title": (item.findtext("title") or "").strip(),
                "url": (item.findtext("link") or url).strip(),
                "location": "India",
            }
            for item in root.findall(".//item")
        ], ""
    if st == 200 and b"joblist has been removed" in body.lower():
        return [], "board_disabled: joblist has been removed"
    return [], f"HTTP {st}" if st != 200 else "Empty Zoho RSS"


def extract_jobs_from_json_generic(obj: Any, base_url: str) -> List[Dict[str, str]]:
    """Extract job dicts from arbitrary XHR JSON responses (Kula AI, Taleo, Dayforce, Eightfold, Phenom)."""
    found: List[Dict[str, str]] = []
    if isinstance(obj, list):
        if obj and all(isinstance(x, dict) for x in obj[:5]):
            for x in obj:
                title = (
                    x.get("title") or x.get("name") or x.get("text")
                    or x.get("jobTitle") or x.get("jobOpeningName") or x.get("positionName")
                )
                if not title and isinstance(x.get("column"), list) and x["column"]:
                    title = str(x["column"][0])
                if title and isinstance(title, str) and 4 <= len(title) <= 140:
                    raw_u = (
                        x.get("job_board_url") or x.get("internalPath") or x.get("url") or x.get("absolute_url")
                        or x.get("jobUrl") or x.get("hostedUrl") or x.get("applyUrl")
                        or x.get("positionUrl") or x.get("slug") or ""
                    )
                    if not raw_u and x.get("id") and "netflix.net" in base_url:
                        raw_u = f"https://explore.jobs.netflix.net/careers/job/{x['id']}"
                    elif not raw_u and "fynd.com" in base_url:
                        raw_u = f"https://careers.fynd.com/careers/gofynd/{x.get('slug') or x.get('id') or ''}"
                    if raw_u:
                        job_url = urllib.parse.urljoin(base_url, str(raw_u))
                    elif "/api/" in base_url:
                        p_u = urllib.parse.urlparse(base_url)
                        job_url = f"{p_u.scheme}://{p_u.netloc}/"
                    else:
                        job_url = base_url
                    loc = x.get("offices") or x.get("location") or x.get("locations") or x.get("city") or x.get("country") or ""
                    if isinstance(loc, list):
                        parts = []
                        for l in loc:
                            if isinstance(l, dict):
                                parts.append(", ".join(filter(None, [l.get("city") or l.get("name"), l.get("state"), l.get("country") or l.get("countryName"), l.get("location")])))
                            else:
                                parts.append(str(l))
                        loc = "; ".join(filter(None, parts))
                    elif isinstance(loc, dict):
                        loc = str(loc.get("name") or loc.get("city") or loc.get("countryName") or "")
                    found.append({"title": title.strip(), "url": job_url, "location": str(loc)})
            if found:
                return found
        for x in obj[:20]:
            res = extract_jobs_from_json_generic(x, base_url)
            if len(res) >= 2:
                return res
    elif isinstance(obj, dict):
        for pref in ("resultItems", "jobs", "jobPostings", "positions", "content", "offers", "data"):
            if pref in obj:
                res = extract_jobs_from_json_generic(obj[pref], base_url)
                if len(res) >= 1:
                    return res
        for v in obj.values():
            res = extract_jobs_from_json_generic(v, base_url)
            if len(res) >= 2:
                return res
    return found


async def fetch_apple_jobs(session, curl_session, url: str, layers_tried, meta: Optional[Dict[str, Any]] = None):
    """Fetch paginated India jobs from jobs.apple.com /api/v1/search."""
    api_url = "https://jobs.apple.com/api/v1/search"
    hdrs = {
        "Content-Type": "application/json",
        "Accept": "application/json",
        "Origin": "https://jobs.apple.com",
        "Referer": "https://jobs.apple.com/en-in/search?location=india-INDC",
    }
    jobs: List[Dict[str, str]] = []
    seen_ids = set()
    page = 1
    total_rec = None
    while page <= 25:
        payload = {
            "query": "",
            "filters": {"locations": ["postLocation-INDC"]},
            "page": page,
            "locale": "en-in",
            "sort": "",
            "format": {"longDate": "MMMM D, YYYY", "mediumDate": "MMM D, YYYY"},
        }
        t0 = time.monotonic()
        try:
            resp = await curl_session.post(api_url, json=payload, headers=hdrs, timeout=15)
            layers_tried.append({
                "layer": "ats_apple", "method": "POST", "url": api_url, "status": resp.status_code,
                "error_type": None if resp.status_code == 200 else f"HTTP_{resp.status_code}",
                "error_msg": None, "elapsed_ms": int((time.monotonic() - t0) * 1000),
                "content_type": "application/json", "body_bytes": len(resp.content), "body_snippet": "",
            })
            if resp.status_code != 200:
                break
            res = json.loads(resp.content).get("res") or {}
            if total_rec is None:
                total_rec = res.get("totalRecords")
            rows = res.get("searchResults") or []
            if not rows:
                break
            added = 0
            for r in rows:
                pid = str(r.get("positionId") or r.get("id") or "")
                title = str(r.get("postingTitle") or "").strip()
                if not title or pid in seen_ids:
                    continue
                seen_ids.add(pid)
                added += 1
                locs = [l.get("name", "") for l in (r.get("locations") or []) if isinstance(l, dict)]
                loc_str = ", ".join(filter(None, locs)) or "India"
                if "india" not in loc_str.lower():
                    loc_str = f"{loc_str}, India"
                jobs.append({
                    "title": title,
                    "url": f"https://jobs.apple.com/en-in/details/{pid}" if pid else "https://jobs.apple.com/en-in/search?location=india-INDC",
                    "location": loc_str,
                })
            if not added or (total_rec is not None and len(jobs) >= total_rec):
                break
            page += 1
        except Exception as exc:
            return jobs, ("" if jobs else f"{type(exc).__name__}: {exc}")
    if meta is not None:
        meta["pages_fetched"] = page
        meta["api_total_reported"] = total_rec
    return jobs, ("" if jobs else "Empty Apple response")


async def fetch_ultipro(session, curl_session, url: str, layers_tried, meta: Optional[Dict[str, Any]] = None):
    """Fetch paginated jobs from UltiPro/UKG LoadSearchResults JSON POST."""
    base = url.split("?")[0].rstrip("/")
    api_url = f"{base}/JobBoardView/LoadSearchResults"
    hdrs = {"Content-Type": "application/json", "Accept": "application/json", "X-Requested-With": "XMLHttpRequest"}
    jobs: List[Dict[str, str]] = []
    skip = 0
    total_cnt = None
    pages = 0
    while pages < 20:
        payload = {
            "opportunitySearch": {
                "Top": 50, "Skip": skip, "QueryString": "",
                "OrderBy": [{"Value": "postedDateDesc", "PropertyName": "PostedDate", "Ascending": False}],
                "Filters": [],
            }
        }
        t0 = time.monotonic()
        try:
            resp = await curl_session.post(api_url, json=payload, headers=hdrs, timeout=15)
            layers_tried.append({
                "layer": "ats_ultipro", "method": "POST", "url": api_url, "status": resp.status_code,
                "error_type": None if resp.status_code == 200 else f"HTTP_{resp.status_code}",
                "error_msg": None, "elapsed_ms": int((time.monotonic() - t0) * 1000),
                "content_type": "application/json", "body_bytes": len(resp.content), "body_snippet": "",
            })
            if resp.status_code != 200:
                break
            pages += 1
            data = json.loads(resp.content)
            if total_cnt is None:
                total_cnt = data.get("totalCount")
            opps = data.get("opportunities") or []
            if not opps:
                break
            for op in opps:
                title = str(op.get("Title") or "").strip()
                oid = str(op.get("Id") or "")
                loc_parts = []
                for l in op.get("Locations") or []:
                    addr = l.get("Address") or {}
                    cntry = (addr.get("Country") or {}).get("Name") or ""
                    p = ", ".join(filter(None, [addr.get("City"), cntry or l.get("LocalizedName")]))
                    if p:
                        loc_parts.append(p)
                if title:
                    jobs.append({
                        "title": title,
                        "url": f"{base}/OpportunityDetail?opportunityId={oid}" if oid else base,
                        "location": "; ".join(dict.fromkeys(loc_parts)),
                    })
            skip += 50
            if len(opps) < 50 or (total_cnt is not None and skip >= total_cnt):
                break
        except Exception as exc:
            return jobs, ("" if jobs else f"{type(exc).__name__}: {exc}")
    if meta is not None:
        meta["pages_fetched"] = pages
        meta["api_total_reported"] = total_cnt
    return jobs, ("" if jobs else "Empty UltiPro response")


async def fetch_xhr_api(session, curl_session, cached_spec: Dict[str, Any], layers_tried, meta: Optional[Dict[str, Any]] = None):
    """Replay a stored JSON XHR request spec with clean pagination for multi-page endpoints."""
    url = html.unescape(cached_spec["target_url"])
    method = cached_spec.get("method", "GET").upper()
    hdrs = {**HEADERS, "Accept": "application/json", **(cached_spec.get("headers") or {})}
    post_data = cached_spec.get("post_data")

    async def do_one(req_u: str, req_body: Any):
        kw: Dict[str, Any] = {"headers": hdrs, "timeout": aiohttp.ClientTimeout(total=15, connect=5)}
        if req_body is not None and method == "POST":
            kw["data"] = req_body if isinstance(req_body, str) else json.dumps(req_body)
        st, _, body, _, _ = await http_req(session, method, req_u, "xhr_api", layers_tried, **kw)
        if st in (403, 429, None):
            t0 = time.monotonic()
            try:
                ckw = {"headers": hdrs, "timeout": 15}
                if req_body is not None and method == "POST":
                    ckw["data"] = req_body if isinstance(req_body, str) else json.dumps(req_body)
                cr = await curl_session.request(method, req_u, **ckw)
                st, body = cr.status_code, cr.content
                layers_tried.append({"layer": "xhr_api_curl", "status": st, "error_type": None if st == 200 else f"HTTP_{st}", "error_msg": None, "elapsed_ms": int((time.monotonic() - t0) * 1000), "content_type": cr.headers.get("content-type", "")[:80], "body_bytes": len(body), "body_snippet": ""})
            except Exception as e:
                return None, b"", f"{type(e).__name__}: {e}"
        return st, body, ""

    # Paginated Appian AEM search handler
    if "careers.appian.com/api/search.handler.json" in url:
        all_jobs: List[Dict[str, str]] = []
        page = 1
        while page <= 15:
            p_u = re.sub(r"(%22pageNumber%22:|\"pageNumber\":)\d+", f"\\g<1>{page}", url)
            p_u = re.sub(r"(%22pageSize%22:|\"pageSize\":)(?:%22|\")\d+(?:%22|\")", "%22pageSize%22:%22100%22", p_u)
            st, body, ferr = await do_one(p_u, None)
            if ferr or st != 200:
                return (all_jobs, "" if all_jobs else (ferr or f"HTTP {st}"))
            d = json.loads(body)
            items = d.get("resultItems") or []
            if not items:
                break
            for it in items:
                locs = [
                    str(tg.get("name") or "").strip()
                    for tg in (it.get("tags") or [])
                    if isinstance(tg, dict) and str(tg.get("value") or "").startswith("jobs-location:")
                ]
                title = str(it.get("name") or "").strip()
                jurl = str(it.get("internalPath") or it.get("url") or "https://careers.appian.com/").strip()
                if title:
                    all_jobs.append({"title": title, "url": jurl, "location": ", ".join(filter(None, locs))})
            tot = int(d.get("totalNumberOfResults") or 0)
            if meta is not None:
                meta["pages_fetched"] = page
                meta["api_total_reported"] = tot
            if len(all_jobs) >= tot:
                break
            page += 1
        return all_jobs, ""

    # Paginated LG Soft India API
    if "globalcareers.lge.com/api/job/v1/jobs" in url:
        all_jobs = []
        page = 1
        while page <= 20:
            p_u = f"https://globalcareers.lge.com/api/job/v1/jobs/?page={page}&size=50"
            st, body, ferr = await do_one(p_u, None)
            if ferr or st != 200:
                return (all_jobs, "" if all_jobs else (ferr or f"HTTP {st}"))
            d = (json.loads(body).get("data") or {})
            rows = d.get("list") or []
            if not rows:
                break
            all_jobs.extend(extract_jobs_from_json_generic(rows, p_u))
            tot = int(d.get("total") or 0)
            tot_pages = int(d.get("pages") or 1)
            if meta is not None:
                meta["pages_fetched"] = page
                meta["api_total_reported"] = tot
            if page >= tot_pages:
                break
            page += 1
        return all_jobs, ""

    # Paginated OpenText India-filtered Phenom widgets POST
    if "careers.opentext.com/widgets" in url and isinstance(post_data, dict):
        all_jobs = []
        offset = 0
        pages = 0
        while pages < 15:
            req_p = {**post_data, "from": offset, "size": 50}
            st, body, ferr = await do_one(url, req_p)
            if ferr or st != 200:
                return (all_jobs, "" if all_jobs else (ferr or f"HTTP {st}"))
            pages += 1
            rs = (json.loads(body).get("refineSearch") or {})
            tot = int(rs.get("totalHits") or 0)
            rows = (rs.get("data") or {}).get("jobs") or []
            if not rows:
                break
            for j in rows:
                rid = str(j.get("reqId") or j.get("jobId") or "")
                all_jobs.append({
                    "title": str(j.get("title") or "").strip(),
                    "url": f"https://careers.opentext.com/global/en/job/{rid}" if rid else "https://careers.opentext.com/global/en/search-results",
                    "location": str(j.get("cityStateCountry") or j.get("location") or "India").replace(", IND", ", India"),
                })
            offset += 50
            if meta is not None:
                meta["pages_fetched"] = pages
                meta["api_total_reported"] = tot
            if offset >= tot:
                break
        return all_jobs, ""

    st, body, ferr = await do_one(url, post_data)
    if ferr:
        return [], ferr
    if st != 200:
        return [], f"HTTP {st}"
    try:
        data = json.loads(body)
    except Exception:
        return [], "Invalid JSON"
    return extract_jobs_from_json_generic(data, url), ""


async def fetch_workable_v3(curl_session, url, layers_tried):
    """Fetch jobs from Workable v3 POST API with 429 retry/backoff."""
    m = re.search(r"accounts/([^/]+)/jobs", url)
    slug = m.group(1) if m else "seekho"
    api_url = f"https://apply.workable.com/api/v3/accounts/{slug}/jobs"
    payload = {"query": "", "location": [], "department": [], "worktype": []}
    for attempt in range(3):
        t0 = time.monotonic()
        try:
            resp = await curl_session.post(api_url, json=payload, headers={"Content-Type": "application/json"}, timeout=15)
            if resp.status_code == 429 and attempt < 2:
                await asyncio.sleep(2 ** (attempt + 1))
                continue
            layers_tried.append({"layer": "ats_workable_v3", "status": resp.status_code, "error_type": None if resp.status_code == 200 else f"HTTP_{resp.status_code}", "error_msg": None, "elapsed_ms": int((time.monotonic() - t0) * 1000), "content_type": "application/json", "body_bytes": len(resp.content), "body_snippet": ""})
            if resp.status_code != 200:
                return [], f"HTTP {resp.status_code}"
            jobs = []
            for j in json.loads(resp.content).get("results", []):
                loc_obj = j.get("location") or {}
                loc_str = ", ".join(filter(None, [loc_obj.get("city"), loc_obj.get("country")])) if isinstance(loc_obj, dict) else str(loc_obj)
                sc = j.get("shortcode", "")
                jobs.append({"title": j.get("title", "").strip(), "url": f"https://apply.workable.com/{slug}/j/{sc}" if sc else url, "location": loc_str})
            return jobs, ""
        except Exception as e:
            return [], f"{type(e).__name__}: {e}"
    return [], "HTTP 429"


async def fetch_xml_rss(session, curl_session, url, layers_tried):
    """Fetch jobs from large RSS/XML job feeds (e.g. Skyworks 3.1 MB RSS)."""
    st, _, body, _, _ = await http_req(session, "GET", url, "xml_rss", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=20, connect=5))
    if st != 200:
        cr = await curl_session.get(url, timeout=20)
        st, body = cr.status_code, cr.content
    if st != 200:
        return [], f"HTTP {st}"
    root = ET.fromstring(body)
    jobs = []
    for tag_name in ("item", "job", "entry"):
        elems = root.findall(f".//{tag_name}")
        if elems:
            for el in elems:
                title = (el.findtext("title") or "").strip()
                link = (el.findtext("link") or el.findtext("url") or url).strip()
                loc = (el.findtext("location") or el.findtext("{http://base.google.com/ns/1.0}location") or "").strip()
                if not loc:
                    loc = ", ".join(filter(None, [
                        (el.findtext("city") or "").strip(),
                        (el.findtext("state") or "").strip(),
                        (el.findtext("country") or "").strip(),
                    ]))
                if title:
                    jobs.append({"title": title, "url": link, "location": loc})
            break
    return jobs, ""


async def fetch_frappe_jobs(session, url, layers_tried):
    """Fetch Frappe job cards (e.g. Vidyalai erp.vidyalai.com/jobs)."""
    st, _, body, _, f_url = await http_req(session, "GET", url, "frappe_jobs", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15, connect=5))
    if st != 200:
        return [], f"HTTP {st}"
    soup = BeautifulSoup(body.decode("utf-8", "ignore"), "html.parser")
    jobs = []
    for card in soup.select('div[name="card"]'):
        h4 = card.find("h4")
        title = " ".join(h4.get_text(" ", strip=True).split()) if h4 else ""
        cid = card.get("id", "")
        if title:
            jobs.append({"title": title, "url": f"{f_url.rstrip('/')}/{cid}" if cid else f_url, "location": "India"})
    return jobs, ""


async def fetch_taleo_html(curl_session, url, layers_tried):
    """Fetch jobs from Taleo joblist.ftl HTML (e.g. Dassault Systèmes)."""
    t0 = time.monotonic()
    cr = None
    for attempt in range(2):
        try:
            cr = await curl_session.get(url, timeout=15)
            break
        except Exception as exc:
            if attempt == 0 and any(k in str(exc).lower() for k in ("timed out", "timeout", "resolving", "dns")):
                await asyncio.sleep(2.0)
                continue
            layers_tried.append({"layer": "taleo_html", "status": None, "error_type": type(exc).__name__, "error_msg": str(exc)[:200], "elapsed_ms": int((time.monotonic() - t0) * 1000), "content_type": "", "body_bytes": 0, "body_snippet": ""})
            return [], f"{type(exc).__name__}: {exc}"
    layers_tried.append({"layer": "taleo_html", "status": cr.status_code, "error_type": None if cr.status_code == 200 else f"HTTP_{cr.status_code}", "error_msg": None, "elapsed_ms": int((time.monotonic() - t0) * 1000), "content_type": "text/html", "body_bytes": len(cr.content), "body_snippet": ""})
    if cr.status_code != 200:
        return [], f"HTTP {cr.status_code}"
    titles = [t for t in re.findall(r'"title"\s*:\s*"([^"]{5,120})"', cr.text) if "refer a candidate" not in t.lower()]
    if not titles:
        soup = BeautifulSoup(cr.text, "html.parser")
        titles = [
            " ".join(a.get_text(" ", strip=True).split())
            for a in soup.select("a[id*='requisitionListInterface']")
            if len(a.get_text(strip=True)) >= 5 and "refer a candidate" not in a.get_text(strip=True).lower()
        ]
    return [{"title": t, "url": url, "location": ""} for t in dict.fromkeys(titles)], ""


async def fetch_freshteam(session, url, layers_tried):
    """Fetch jobs from Freshteam HTML board."""
    st, _, body, _, f_url = await http_req(
        session, "GET", url, "ats_freshteam", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15, connect=5)
    )
    if st != 200:
        return [], f"HTTP {st}"
    soup = BeautifulSoup(body.decode("utf-8", "ignore"), "html.parser")
    jobs = []
    for a in soup.find_all("a", href=True):
        if "/jobs/" in a["href"]:
            title = " ".join(a.get_text(" ", strip=True).split())
            if len(title) >= 4:
                jobs.append({"title": title, "url": urllib.parse.urljoin(f_url, a["href"]), "location": ""})
    return jobs, ""


async def fetch_icims(session, url, layers_tried):
    """Fetch jobs from iCIMS search portal."""
    search_url = url if "in_iframe=1" in url else url.rstrip("/") + "/jobs/search?in_iframe=1"
    st, _, body, _, f_url = await http_req(
        session, "GET", search_url, "ats_icims", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15, connect=5)
    )
    if st != 200:
        return [], f"HTTP {st}"
    soup = BeautifulSoup(body.decode("utf-8", "ignore"), "html.parser")
    jobs = []
    for a in soup.select("a.iCIMS_Anchor"):
        title = " ".join(a.get_text(" ", strip=True).split())
        if len(title) >= 6:
            jobs.append({"title": title, "url": urllib.parse.urljoin(f_url, a.get("href", "")), "location": ""})
    return jobs, ""


PW_SEM = asyncio.Semaphore(5)


async def fetch_playwright_dom(browser, url, layers_tried):
    """Render JS-heavy board via Playwright and extract clean job links + XHR jobs."""
    if browser is None:
        return [], "Playwright unavailable"
    async with PW_SEM:
        t0 = time.monotonic()
        ctx = await browser.new_context(user_agent=HEADERS["User-Agent"])
        page = await ctx.new_page()
        xhr_jobs: List[Dict[str, str]] = []

        async def handle_route(route):
            if route.request.resource_type in ("image", "media", "font", "stylesheet"):
                await route.abort()
            else:
                await route.continue_()

        await page.route("**/*", handle_route)

        async def on_resp(resp):
            try:
                if resp.status == 200 and "json" in resp.headers.get("content-type", "").lower():
                    if any(k in resp.url.lower() for k in ("job", "career", "position", "opening", "posting", "requisition")):
                        extracted = extract_jobs_from_json_generic(await resp.json(), resp.url)
                        if len(extracted) > len(xhr_jobs):
                            xhr_jobs.clear()
                            xhr_jobs.extend(extracted)
            except Exception:
                pass

        page.on("response", on_resp)
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=30000)
            try:
                await page.wait_for_load_state("networkidle", timeout=6000)
            except Exception:
                pass
            html_text = await page.content()
            dom_jobs = parse_html_links(html_text, page.url, url)
            if not dom_jobs and not xhr_jobs:
                await page.wait_for_timeout(2000)
                html_text = await page.content()
                dom_jobs = parse_html_links(html_text, page.url, url)
            jobs = xhr_jobs if len(xhr_jobs) >= len(dom_jobs) else dom_jobs
            layers_tried.append({"layer": "playwright_dom", "status": 200, "error_type": None, "error_msg": None, "elapsed_ms": int((time.monotonic() - t0) * 1000), "content_type": "text/html", "body_bytes": len(html_text), "body_snippet": ""})
            if not jobs and re.search(r"we['’]re not hiring right now|no open positions|no current openings", html_text, re.I):
                return [], "valid_empty_board"
            return jobs, ""
        except Exception as e:
            layers_tried.append({"layer": "playwright_dom", "status": None, "error_type": type(e).__name__, "error_msg": str(e)[:200], "elapsed_ms": int((time.monotonic() - t0) * 1000), "content_type": "", "body_bytes": 0, "body_snippet": ""})
            return [], f"{type(e).__name__}: {e}"
        finally:
            try:
                await ctx.close()
            except Exception:
                pass


async def fetch_smartrecruiters(session, url, layers_tried):
    parts = [p for p in urllib.parse.urlparse(url).path.split("/") if p]
    if not parts:
        return [], "Missing SmartRecruiters slug"
    slug = parts[0]
    jobs = []
    offset = 0
    while True:
        api_url = f"https://api.smartrecruiters.com/v1/companies/{slug}/postings?limit=100&offset={offset}"
        st, _, body, _, _ = await http_req(
            session, "GET", api_url, "ats_smartrecruiters", layers_tried, timeout=aiohttp.ClientTimeout(total=20)
        )
        if st != 200:
            return (jobs, "" if jobs else f"HTTP {st}")
        data = json.loads(body)
        content = data.get("content", [])
        if not content:
            break
        for j in content:
            loc_obj = j.get("location") or {}
            city = str(loc_obj.get("city") or "").strip()
            country = str(loc_obj.get("country") or "").strip()
            if country.lower() == "in":
                country = "India"
            jobs.append({
                "title": j.get("name", "").strip(),
                "url": f"https://jobs.smartrecruiters.com/{slug}/{j.get('id', '')}",
                "location": ", ".join(filter(None, [city, country])),
            })
        offset += 100
        if offset >= data.get("totalFound", 0):
            break
    return jobs, ""


async def fetch_amazon(session, url, layers_tried):
    jobs = []
    seen_u = set()
    for kw in ("intern", "sde", "software", "apprentice", "graduate"):
        offset = 0
        while True:
            api_url = f"https://www.amazon.jobs/en/search.json?result_limit=100&offset={offset}&normalized_country_code[]=IND&base_query={kw}"
            st, _, body, _, _ = await http_req(
                session, "GET", api_url, "ats_amazon", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=20)
            )
            if st != 200:
                break
            data = json.loads(body)
            batch = data.get("jobs", [])
            if not batch:
                break
            for j in batch:
                j_url = f"https://www.amazon.jobs{j.get('job_path', '')}"
                if j_url in seen_u:
                    continue
                seen_u.add(j_url)
                jobs.append({
                    "title": j.get("title", "").strip(),
                    "url": j_url,
                    "location": j.get("normalized_location") or j.get("location") or "India",
                })
            offset += 100
            if offset >= data.get("hits", 0):
                break
    return jobs, ("" if jobs else "No Amazon India jobs")


async def fetch_simple_json_ats(session, ats, url, layers_tried):
    parsed = urllib.parse.urlparse(url)
    host = parsed.netloc
    slug = host.split(".")[0]
    path_parts = [p for p in parsed.path.split("/") if p]

    if ats == "workable" and path_parts:
        api_url = f"https://apply.workable.com/api/v1/widget/accounts/{path_parts[0]}"
        key, t_k, u_k, l_k = "jobs", "title", "url", "city"
    elif ats == "rippling" and path_parts:
        b_slug = path_parts[1] if len(path_parts) > 1 and path_parts[0] in ("es-ES", "en-US") else path_parts[0]
        api_url = f"https://api.rippling.com/platform/api/ats/v1/board/{b_slug}/jobs"
        key, t_k, u_k, l_k = None, "name", "url", "workLocation"
    elif ats == "gem" and path_parts:
        api_url = f"https://api.gem.com/job_board/v0/{path_parts[0]}/job_posts/"
        key, t_k, u_k, l_k = None, "title", "absolute_url", "location"
    elif ats == "bamboohr":
        api_url = f"https://{host}/careers/list"
        key, t_k, u_k, l_k = "result", "jobOpeningName", "id", "location"
    elif ats == "breezy":
        api_url = f"https://{host}/json"
        key, t_k, u_k, l_k = None, "name", "url", "location"
    elif ats == "pinpoint":
        api_url = f"https://{host}/postings.json"
        key, t_k, u_k, l_k = "data", "title", "url", "location"
    elif ats == "recruitee":
        api_url = f"https://{host}/api/offers/"
        key, t_k, u_k, l_k = "offers", "title", "careers_url", "location"
    else:
        return [], f"Unsupported {ats}"

    st, _, body, _, _ = await http_req(
        session, "GET", api_url, f"ats_{ats}", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15)
    )
    if st != 200:
        return [], f"HTTP {st}"
    data = json.loads(body)
    items = data.get(key, []) if key else (data if isinstance(data, list) else [])
    jobs = []
    for j in items:
        if not isinstance(j, dict):
            continue
        raw_loc = j.get("locations") or j.get(l_k, "")
        if isinstance(raw_loc, list):
            parts = []
            for el in raw_loc:
                if isinstance(el, dict):
                    parts.append(", ".join(filter(None, [el.get("city") or el.get("name"), el.get("state"), el.get("countryName")])))
                else:
                    parts.append(str(el))
            loc = "; ".join(filter(None, parts))
        elif isinstance(raw_loc, dict):
            loc = raw_loc.get("name") or raw_loc.get("city") or ""
        else:
            loc = str(raw_loc)
        j_url = str(j.get(u_k, url))
        if ats == "bamboohr" and j_url.isdigit():
            j_url = f"https://{host}/careers/{j_url}"
        jobs.append({"title": str(j.get(t_k, "")).strip(), "url": j_url, "location": str(loc)})
    return jobs, ""


async def fetch_xml_rss_ats(session, ats, url, layers_tried):
    host = urllib.parse.urlparse(url).netloc
    api_url = f"https://{host}/xml" if ats == "personio" else f"https://{host}/jobs.rss"
    st, _, body, _, _ = await http_req(
        session, "GET", api_url, f"ats_{ats}", layers_tried, timeout=aiohttp.ClientTimeout(total=15)
    )
    if st != 200:
        return [], f"HTTP {st}"
    root = ET.fromstring(body)
    jobs = []
    if ats == "personio":
        for pos in root.findall(".//position"):
            title = (pos.findtext("name") or "").strip()
            pid = pos.findtext("id") or ""
            loc = pos.findtext("office") or ""
            jobs.append({"title": title, "url": f"https://{host}/job/{pid}", "location": loc})
    else:
        for item in root.findall(".//item"):
            jobs.append(
                {
                    "title": (item.findtext("title") or "").strip(),
                    "url": (item.findtext("link") or url).strip(),
                    "location": "",
                }
            )
    return jobs, ""


# --- Layer 2: JSON-LD, Sitemap, HTML ---
def parse_json_ld(html_text: str, base_url: str) -> List[Dict[str, str]]:
    soup = BeautifulSoup(html_text, "html.parser")
    jobs = []
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
        except Exception:
            continue
        nodes = data.get("@graph", [data]) if isinstance(data, dict) else (data if isinstance(data, list) else [])
        for node in nodes:
            if isinstance(node, dict) and node.get("@type") == "JobPosting":
                loc_obj = node.get("jobLocation", {})
                loc_str = ""
                if isinstance(loc_obj, dict):
                    addr = loc_obj.get("address", {})
                    if isinstance(addr, dict):
                        loc_str = ", ".join(filter(None, [addr.get("addressLocality"), addr.get("addressCountry")]))
                jobs.append(
                    {
                        "title": str(node.get("title", "")).strip(),
                        "url": urllib.parse.urljoin(base_url, str(node.get("url", base_url))),
                        "location": loc_str,
                    }
                )
    return jobs


BOILERPLATE_TEXT_RE = re.compile(
    r"(?:skip to|cookie|privacy|terms|sign in|log in|learn more|read more|"
    r"schedule a demo|read the docs|main navigation|about us|contact us|"
    r"career development|news & insights|fraudulent activity|company overview|"
    r"talent community|view all|explore early careers|our story|community central|"
    r"go to navigation|jump to content|update cookies|"
    r"view & apply|explore roles|explore more|see all jobs|view open roles|"
    r"view open internships|or send us your resume|hot jobs\.?\s*career tips|"
    r"for more details|internships section|linkedin page|available positions|easy apply on linkedin|"
    r"continue reading|sign up in just|find my new role|explore careers at .* office|"
    r"workplace diversity|employee resource groups|economic times|india today|"
    r"ambitionbox|kantar brandz|among top \d+ companies|top \d+ companies in india|"
    r"business leadership program get set|our professions|general inspection audit consulting|"
    r"access the personal data protection notice)",
    re.IGNORECASE,
)
EXACT_JUNK_RE = re.compile(
    r"^(?:test|positions|\d+\s+open roles?|\w+\s+\d+\s+jobs?|.*requirements|"
    r"search results|jobs?|careers|apply now.*|apply by email|access my profile|"
    r"something looks off\?|back to feed|see the open job|javascript|"
    r"transcript\s*\(pdf.*|→?\s*explore .* jobs|view job listings|"
    r"entry-level roles|explore early career roles.*|.*open vacancies in .*|"
    r"see full role description|where we['’]re hiring|"
    r".*job openings|.*interns & grads|.*internships?\s*&\s*new\s*grads?|.*disciplines|job xml-feed|"
    r"life at .*|india \d+ open roles?|internships?|culture|alumni|"
    r"university|university programs?|meet seagate|hiring process|data|legal|"
    r"full time positions|jobs in india (?:physical|virtual)|"
    r"d\.?\s*e\.?\s*shaw india website|south east asia and india|"
    r"assessed internships?|trainee program graduates europe|→\s*corporate jobs and more)$",
    re.IGNORECASE,
)
BAD_HREF_PATH_RE = re.compile(
    r"(?:/(?:blog|docs|pricing|legal|privacy|terms|about|contact|news|resources|trust-and-securities-services|life-at|diversity|offices)/|"
    r"https?://(?:blog|news)\.|gem\.com/form|economictimes|indiatoday|ambitionbox|kantar|glassdoor|youtube\.com|\.xml$)",
    re.IGNORECASE,
)
JOB_HREF_RE = re.compile(
    r"(?:/(?:job|jobs|opening|openings|position|positions|role|roles|req|vacancy|vacancies|apply|details)/|"
    r"[0-9a-f]{8}-[0-9a-f]{4}-|/\d{5,})",
    re.IGNORECASE,
)
NOISE_ELEM_RE = re.compile(
    r"(?:cookie|consent|nav|menu|footer|header|sidebar|modal|skip-link)",
    re.IGNORECASE,
)


def parse_html_links(html_text: str, final_url: str, orig_url: str) -> List[Dict[str, str]]:
    soup = BeautifulSoup(html_text, "html.parser")
    for tag in soup.find_all(["header", "nav", "footer", "aside"]):
        tag.decompose()
    to_remove = []
    for tag in soup.find_all(True):
        if not getattr(tag, "attrs", None):
            continue
        attrs = " ".join(filter(None, [
            " ".join(tag.get("class", [])) if isinstance(tag.get("class"), list) else str(tag.get("class") or ""),
            str(tag.get("id") or ""),
            str(tag.get("role") or ""),
        ]))
        if attrs and NOISE_ELEM_RE.search(attrs) and not tag.find("a", href=JOB_HREF_RE):
            to_remove.append(tag)
    for tag in to_remove:
        if getattr(tag, "attrs", None) is not None:
            tag.decompose()

    jobs = []
    seen_titles = set()
    for tag in soup.find_all("a", href=True):
        href = str(tag["href"]).strip()
        if not href or href.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        text = " ".join(tag.get_text(" ", strip=True).split())
        text = re.sub(r"\s*\(Opens in a new (?:window|tab)\)\s*$", "", text, flags=re.I).strip()
        if len(text) < 10 or len(text) > 140 or text.lower() in GENERIC_NAV_LABELS:
            continue
        if BOILERPLATE_TEXT_RE.search(text) or EXACT_JUNK_RE.match(text):
            continue
        job_url = html.unescape(urllib.parse.urljoin(final_url.rstrip("/") + "/", href).rstrip("/")).replace('"', "")
        if job_url in (final_url.rstrip("/"), orig_url.rstrip("/")) or BAD_HREF_PATH_RE.search(job_url):
            continue
        if "bluebex" in job_url.lower() and "/jobs/" in job_url.lower() and len(text.split()) <= 3:
            text = job_url.rstrip("/").split("/")[-1].replace("-", " ").title()
        parent_text = " ".join(tag.parent.get_text(" ", strip=True).split()) if tag.parent else ""
        looks_like_job = bool(JOB_HREF_RE.search(job_url)) or bool(
            re.search(r"\b(remote|hybrid|onsite|full[- ]?time|intern|bengaluru|bangalore|india|mumbai|hyderabad|pune)\b", parent_text, re.I)
            and len(text.split()) >= 2
        )
        if not looks_like_job:
            continue
        key = text.lower()
        if key not in seen_titles:
            seen_titles.add(key)
            jobs.append({"title": text, "url": job_url, "location": ""})
    # Also extract JS-bound card grids without <a> tags (e.g. Flipkart Careers .job-card)
    if not jobs:
        for card in soup.select(".job-card, .job-item"):
            h = card.find(["h6", "h4", "h3", "h5"])
            if not h:
                continue
            title = " ".join(h.get_text(" ", strip=True).split())
            if len(title) < 4 or title.lower() in seen_titles:
                continue
            loc_el = card.select_one(".location, [class*='location']")
            loc_txt = " ".join(loc_el.get_text(" ", strip=True).split()) if loc_el else ""
            loc_txt = re.sub(r"^Location\s*:\s*", "", loc_txt, flags=re.I).strip()
            seen_titles.add(title.lower())
            jobs.append({"title": title, "url": final_url, "location": loc_txt})
    return jobs


async def fetch_google_careers(session, curl_session, url: str, layers_tried: List[Dict[str, Any]], meta: Optional[Dict[str, Any]] = None):
    """Parse AF_initDataCallback ds:1 embedded JSON from Google Careers India results with pagination."""
    jobs = []
    seen_ids = set()
    pages = 0
    for q in ("", "intern", "student", "apprentice", "graduate"):
        for page_num in range(1, 21):
            q_part = f"&q={urllib.parse.quote(q)}" if q else ""
            target = f"https://www.google.com/about/careers/applications/jobs/results/?location=India{q_part}&page={page_num}"
            st, _, body, _, _ = await http_req(
                session, "GET", target, "google_careers", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=20)
            )
            pages += 1
            if st != 200 or not body:
                break
            html_str = body.decode("utf-8", "ignore")
            idx = html_str.find("key: 'ds:1'")
            if idx == -1:
                break
            m = re.search(r"data:(\[.*?\])\s*,\s*sideChannel", html_str[idx : idx + 350000], re.S)
            if not m:
                break
            added_this_page = 0
            try:
                gd = json.loads(m.group(1))
                rows = gd[0] if gd and isinstance(gd[0], list) else []
                if not rows:
                    break
                for row in rows:
                    if not isinstance(row, list) or len(row) < 3:
                        continue
                    jid = str(row[0] or "")
                    title = str(row[1] or "").strip()
                    jurl = str(row[2] or target).strip()
                    loc_str = "India"
                    if len(row) > 9 and isinstance(row[9], list) and row[9]:
                        locs = [str(l[0]) for l in row[9] if isinstance(l, list) and l and l[0]]
                        if locs:
                            loc_str = " | ".join(locs)
                    if title and jid not in seen_ids:
                        seen_ids.add(jid)
                        added_this_page += 1
                        jobs.append({"title": title, "url": jurl, "location": loc_str})
            except Exception:
                break
            if added_this_page == 0:
                break
    if meta is not None:
        meta["pages_fetched"] = pages
    return jobs, ("" if jobs else "No Google ds:1 jobs parsed")


def extract_sitemap_title(loc_url: str) -> str:
    """Walk sitemap URL segments right-to-left skipping numeric IDs, 24+ hex hashes, UUIDs, and generic tokens."""
    p = urllib.parse.urlparse(loc_url)
    segs = [urllib.parse.unquote(s) for s in p.path.split("/") if s]
    skip = {
        "job", "jobs", "career", "careers", "position", "positions",
        "apply", "en", "us", "uk", "de", "nl", "fr", "es", "ja", "zh", "global", "external", "search",
    }
    for seg in reversed(segs):
        low = seg.lower().strip()
        if (
            not low
            or low in skip
            or re.match(r"^\d+$", low)
            or re.match(r"^[0-9a-f]{24,}$", low)
            or re.match(r"^[0-9a-f]{8}-[0-9a-f]{4}-", low)
            or re.match(r"^(?:mer|dai)[0-9a-z]{5,}$", low)
        ):
            continue
        cleaned = re.sub(r"-\d{4,}(?:-(?:mer|dai)[0-9a-z]+)?$", "", seg, flags=re.I)
        cleaned = re.sub(r"^(?:mer|dai)[0-9a-z]+-", "", cleaned, flags=re.I)
        return cleaned.replace("-", " ").lstrip("(").strip()
    return ""


async def fetch_sitemap_jobs(session, curl_session, base_url: str, layers_tried: List[Dict[str, Any]], meta: Optional[Dict[str, Any]] = None) -> List[Dict[str, str]]:
    parsed = urllib.parse.urlparse(base_url)
    netloc_low = parsed.netloc.lower()
    if "imperva.com" in netloc_low or any(netloc_low.endswith(h) for h in AGGREGATOR_HOSTS):
        return []
    root = f"{parsed.scheme}://{parsed.netloc}"
    eu_gender_re = re.compile(r"\b(m/f/d|w/m/d|f/m/x|m f d|w m d|f m x|gn)\b", re.I)
    slug_job_re = re.compile(r"/(?:en|de|global)/[^/]+-\d{4,}(?:-[a-z0-9]+)?$", re.I)
    is_dedicated_careers_host = netloc_low.startswith(("careers.", "jobs."))
    candidate_paths: List[str] = []
    if parsed.path.lower().endswith(".xml"):
        candidate_paths.append(parsed.path)
    for dp in ("/sitemap.xml", "/sitemap_index.xml", "/en-sitemap.xml"):
        if dp not in candidate_paths:
            candidate_paths.append(dp)
    for path in candidate_paths:
        st, _, body, _, _ = await http_req(
            session, "GET", root + path, "sitemap", layers_tried, timeout=aiohttp.ClientTimeout(total=10, connect=5), ssl=False
        )
        if st in (403, None) and curl_session is not None:
            try:
                cr = await curl_session.get(root + path, timeout=10)
                st, body = cr.status_code, cr.content
            except Exception:
                pass
        if st == 200 and b"<loc>" in body:
            locs = re.findall(r"<loc>(https?://[^<]+)</loc>", body.decode("utf-8", "ignore"))
            child_maps = [
                l for l in locs
                if l.endswith(".xml")
                and (
                    re.search(r"/(?:job|jobs|career|careers|position|positions|opening|openings|vacanc|recruit)", l, re.I)
                    or (is_dedicated_careers_host and re.search(r"sitemap\d*\.xml$", l, re.I))
                )
                and not re.search(r"/(?:us|de|fr|jp|br|kr|es|nl|zh|blog|article|news|used-car|rto|challan|product|page|tag|author)/|(?:de|fr|nl|es|zh|jp)-sitemap|\.pdf", l, re.I)
            ]
            for cm in child_maps:
                cst, _, cbody, _, _ = await http_req(
                    session, "GET", cm, "sitemap_child", layers_tried, timeout=aiohttp.ClientTimeout(total=10, connect=5), ssl=False
                )
                if cst in (403, None) and curl_session is not None:
                    try:
                        cr2 = await curl_session.get(cm, timeout=10)
                        cst, cbody = cr2.status_code, cr2.content
                    except Exception:
                        pass
                if cst == 200 and b"<loc>" in cbody:
                    locs.extend(re.findall(r"<loc>(https?://[^<]+)</loc>", cbody.decode("utf-8", "ignore")))

            # Deduplicate multilingual sitemap URLs sharing trailing job ID (prefer /en/)
            dedup_by_id: Dict[str, str] = {}
            no_id_locs: List[str] = []
            for loc in locs:
                low = loc.lower()
                if low.endswith(".xml") or "/blog/" in low or "/category/" in low:
                    continue
                if re.search(r"/(?:de|fr|nl|es|zh|ja|ko|pt)/", low) and not re.search(r"/(?:en|en-us|en-gb|en-in|us/en|global/en)/", low):
                    continue
                if not (any(k in low for k in ("/job/", "/jobs/", "/careers/", "/position/")) or slug_job_re.search(low)):
                    continue
                jid_hits = re.findall(r"(?:[-_/]|jid-)([0-9]{5,}|R\d{5,}|JR-?\d+|(?:mer|dai)[0-9a-z]{5,})(?=$|/)", loc, re.I)
                if jid_hits:
                    jid = jid_hits[-1].upper()
                    prev = dedup_by_id.get(jid)
                    is_en = bool(re.search(r"/(?:en|en-us|en-gb|en-in|us/en|global/en)/", low))
                    if prev is None or (is_en and not re.search(r"/(?:en|en-us|en-gb|en-in|us/en|global/en)/", prev.lower())):
                        dedup_by_id[jid] = loc
                else:
                    no_id_locs.append(loc)

            candidate_locs = list(dedup_by_id.values()) + no_id_locs
            candidate_locs.sort(
                key=lambda u: (
                    0 if (LEVEL_RE.search(normalize_role_text(u)) and INDIA_RE.search(normalize_role_text(u)))
                    else (1 if LEVEL_RE.search(normalize_role_text(u)) else 2)
                )
            )

            pre_items: List[Dict[str, str]] = []
            need_fetch_idxs: List[int] = []
            for loc in candidate_locs:
                slug_title = extract_sitemap_title(loc)
                if not slug_title:
                    continue
                stripped_path = LOCALE_PREFIX_RE.sub("/", urllib.parse.urlparse(loc).path or "/")
                norm_path = normalize_role_text(stripped_path)
                if eu_gender_re.search(slug_title) and not INDIA_RE.search(norm_path):
                    continue
                loc_hint = "India" if INDIA_RE.search(norm_path) else ""
                m_for_path = NON_INDIA_REGION_RE.search(normalize_role_text(slug_title + " " + norm_path))
                if not loc_hint and m_for_path:
                    loc_hint = m_for_path.group(0)
                idx_item = len(pre_items)
                pre_items.append({"title": slug_title, "url": loc, "location": loc_hint})
                norm_cand = normalize_role_text(slug_title + " " + norm_path)
                if LEVEL_RE.search(norm_cand) and not loc_hint and len(need_fetch_idxs) < 25:
                    need_fetch_idxs.append(idx_item)

            if meta is not None:
                meta["api_total_reported"] = len(candidate_locs)
                meta["pages_fetched"] = 1 + len(child_maps)

            async def fetch_detail(idx: int):
                item_url = pre_items[idx]["url"]
                jst, _, jbody, _, _ = await http_req(
                    session, "GET", item_url, "sitemap_job_page", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=8, connect=4), ssl=False
                )
                if jst == 403 and curl_session is not None:
                    try:
                        jcr = await curl_session.get(item_url, timeout=8)
                        jst, jbody = jcr.status_code, jcr.content
                    except Exception:
                        pass
                if jst == 200 and jbody:
                    j_text = jbody.decode("utf-8", "ignore")
                    ld_jobs = parse_json_ld(j_text, item_url)
                    if ld_jobs:
                        if ld_jobs[0].get("title"):
                            pre_items[idx]["title"] = ld_jobs[0]["title"]
                        if ld_jobs[0].get("location"):
                            pre_items[idx]["location"] = ld_jobs[0]["location"]
                    if not pre_items[idx]["location"]:
                        jsoup = BeautifulSoup(j_text, "html.parser")
                        for tag in jsoup.find_all(["header", "nav", "footer", "aside", "select", "script", "style"]):
                            tag.decompose()
                        if not ld_jobs:
                            h1 = jsoup.find("h1")
                            if h1:
                                h1_t = " ".join(h1.get_text(" ", strip=True).split())
                                if 5 <= len(h1_t) <= 120:
                                    pre_items[idx]["title"] = h1_t
                        loc_elems = jsoup.select("[class*='location'], [data-automation-id*='location'], [itemprop='jobLocation'], [data-ph-at-id*='location']")
                        loc_txt = " ".join(" ".join(el.get_text(" ", strip=True).split()) for el in loc_elems[:5])
                        m_for_el = NON_INDIA_REGION_RE.search(loc_txt)
                        m_in_el = INDIA_RE.search(loc_txt)
                        if m_in_el:
                            pre_items[idx]["location"] = loc_txt[:120]
                        elif m_for_el:
                            pre_items[idx]["location"] = m_for_el.group(0)

            for bi in range(0, len(need_fetch_idxs), 5):
                await asyncio.gather(*(fetch_detail(i) for i in need_fetch_idxs[bi : bi + 5]), return_exceptions=True)

            if pre_items:
                return pre_items
    return []


def make_shared_board_key(ats: str, target_url: str) -> Optional[Tuple[str, str, str]]:
    """Return canonical key for shared ATS tenants so distinct companies never collide."""
    p = urllib.parse.urlparse(target_url)
    host = p.netloc.lower()
    path = p.path.strip("/").lower()
    qs = urllib.parse.parse_qs(p.query)
    sorted_q = "&".join(f"{k}={','.join(sorted(v))}" for k, v in sorted(qs.items()))
    parts = [x for x in path.split("/") if x]
    if ats in ("xhr_api", "xml_rss", "frappe_jobs", "taleo_html", "sitemap", "playwright_dom", "apple_jobs", "ultipro"):
        return (ats, host, f"{path}?{sorted_q}" if sorted_q else path)
    if ats == "greenhouse" or "greenhouse.io" in host:
        if "embed/job_board" in path and "for" in qs:
            return ("greenhouse", qs["for"][0].lower(), "")
        if len(parts) >= 3 and parts[0] == "v1" and parts[1] == "boards":
            return ("greenhouse", parts[2].lower(), sorted_q)
        return ("greenhouse", parts[0].lower() if parts else host, sorted_q)
    if ats == "workday" or "myworkdayjobs.com" in host:
        m = re.search(r"https?://([^/]+\.myworkdayjobs\.com)(?:/[a-z]{2}-[A-Z]{2})?/([^/?#]+)", target_url, re.I)
        if m:
            return ("workday", m.group(1).lower(), m.group(2).lower())
    if ats == "oraclecloud" or "oraclecloud.com" in host or "/hcmui/candidateexperience" in path:
        if host == "hdjq.fa.us2.oraclecloud.com":
            return ("oraclecloud", host, "shared_hdjq")
        ms = re.search(r"/sites/([^/?#]+)", path, re.I)
        if ms:
            return ("oraclecloud", host, ms.group(1).lower())
    if ats == "eightfold" or "eightfold.ai" in host:
        dom = qs.get("domain", [""])[0].lower()
        return ("eightfold", host, dom or (parts[0].lower() if parts else ""))
    if ats == "lever":
        return ("lever", "eu" if ".eu." in host else "us", parts[0].lower() if parts else "")
    if ats in ("ashby", "smartrecruiters"):
        return (ats, ats, parts[0].lower() if parts else "")
    if ats in ("keka", "workable", "workable_v3", "zohorecruit", "freshteam", "bamboohr", "breezy", "pinpoint", "recruitee", "rippling", "gem"):
        return (ats, host, f"{path}?{sorted_q}" if sorted_q else path)
    return None


def filter_junk_jobs(jobs: List[Dict[str, str]]) -> List[Dict[str, str]]:
    """Reject boilerplate nav labels, bare numeric IDs, and junk titles across all layers."""
    clean = []
    for j in jobs:
        t = (j.get("title") or "").strip()
        if not t or len(t) < 3:
            continue
        if re.match(r"^[\d\s\-]+$", t):
            continue
        if EXACT_JUNK_RE.match(t) or BOILERPLATE_TEXT_RE.search(t):
            continue
        clean.append(j)
    return clean


# --- Orchestrator per company ---
async def check_company(
    sem: asyncio.Semaphore,
    session: aiohttp.ClientSession,
    curl_session: CurlAsyncSession,
    item: Dict[str, str],
    ats_cache: Dict[str, Dict[str, str]],
    logger: FailureLogger,
    browser: Any = None,
    shared_cache: Optional[Dict[Tuple[str, str, str], asyncio.Future]] = None,
) -> Tuple[str, str, int, List[Dict[str, str]], str, List[Dict[str, str]], str, bool]:
    company, orig_url, ctc = item["company"], item["url"], item["ctc"]
    cached = ats_cache.get(company.strip().casefold(), {})
    if not isinstance(cached, dict):
        cached = {}
    ats = cached.get("ats", "unknown")
    target_url = html.unescape(cached.get("target_url", orig_url))
    final_url = html.unescape(cached.get("final_url", orig_url))

    layers_tried: List[Dict[str, Any]] = []
    raw_jobs: List[Dict[str, str]] = []
    err = ""
    hdrs_hint: Dict[str, str] = {}
    last_body = b""
    last_ct = ""
    last_status: Optional[int] = None

    meta: Dict[str, Any] = {
        "queries_run": [], "facets_india_applied": False,
        "api_total_reported": None, "pages_fetched": 1,
        "stop_reason": "exhausted", "detail_fetches_made": 0,
    }
    t0_comp = time.monotonic()
    board_key = make_shared_board_key(ats, cached.get("api_url") or target_url)
    own_future: Optional[asyncio.Future] = None
    cache_hit = False

    if shared_cache is not None and board_key is not None:
        if board_key in shared_cache:
            try:
                c_ats, c_jobs, c_err, c_meta, c_layers, _c_final = await shared_cache[board_key]
                t0_comp = time.monotonic()
                ats = c_ats
                raw_jobs = [dict(x) for x in c_jobs]
                err = c_err
                meta = {**c_meta}
                layers_tried = list(c_layers)
                cache_hit = True
            except Exception:
                cache_hit = False
        else:
            own_future = asyncio.get_running_loop().create_future()
            shared_cache[board_key] = own_future

    if not cache_hit:
      try:
       async with sem:
        t0_comp = time.monotonic()
        if "linkedin.com" in target_url.lower():
            err = "linkedin_999_non_scrapable"
            meta["stop_reason"] = "bot_blocked"
        # Layer 1: ATS APIs
        elif ats == "greenhouse" or re.search(r"(?:job-boards|boards)(?:\.eu)?\.greenhouse\.io", target_url, re.I):
            ats = "greenhouse"
            raw_jobs, err = await fetch_greenhouse(session, target_url, layers_tried)
        elif ats == "lever" or "lever.co" in target_url.lower():
            ats = "lever"
            raw_jobs, err = await fetch_lever(session, target_url, layers_tried)
        elif ats == "ashby" or "ashbyhq.com" in target_url.lower():
            ats = "ashby"
            raw_jobs, err = await fetch_ashby(session, target_url, layers_tried)
        elif ats == "workday" or "myworkdayjobs.com" in target_url.lower():
            ats = "workday"
            raw_jobs, err = await fetch_workday(curl_session, target_url, layers_tried, meta)
        elif ats == "oraclecloud" or "oraclecloud.com" in target_url.lower() or "/hcmui/candidateexperience" in target_url.lower():
            ats = "oraclecloud"
            raw_jobs, err = await fetch_oraclecloud(session, target_url, layers_tried, meta)
        elif ats == "eightfold" or "eightfold.ai" in target_url.lower():
            ats = "eightfold"
            raw_jobs, err = await fetch_eightfold(session, target_url, layers_tried, meta)
        elif ats == "keka" or "keka.com" in target_url.lower():
            ats = "keka"
            raw_jobs, err = await fetch_keka(session, target_url, layers_tried)
        elif ats == "zohorecruit" or "zohorecruit." in target_url.lower():
            ats = "zohorecruit"
            raw_jobs, err = await fetch_zohorecruit(session, target_url, layers_tried)
        elif ats == "smartrecruiters" or "smartrecruiters.com" in target_url.lower():
            ats = "smartrecruiters"
            raw_jobs, err = await fetch_smartrecruiters(session, target_url, layers_tried)
        elif ats == "amazon" or "amazon.jobs" in target_url.lower():
            ats = "amazon"
            raw_jobs, err = await fetch_amazon(session, target_url, layers_tried)
        elif ats in ("workable", "rippling", "gem", "bamboohr", "breezy", "pinpoint", "recruitee"):
            raw_jobs, err = await fetch_simple_json_ats(session, ats, target_url, layers_tried)
        elif ats in ("personio", "teamtailor"):
            raw_jobs, err = await fetch_xml_rss_ats(session, ats, target_url, layers_tried)
        elif ats == "freshteam":
            raw_jobs, err = await fetch_freshteam(session, target_url, layers_tried)
        elif ats == "icims":
            raw_jobs, err = await fetch_icims(session, target_url, layers_tried)
        elif ats == "workable_v3":
            raw_jobs, err = await fetch_workable_v3(curl_session, target_url, layers_tried)
        elif ats == "xml_rss":
            raw_jobs, err = await fetch_xml_rss(session, curl_session, target_url, layers_tried)
        elif ats == "frappe_jobs":
            raw_jobs, err = await fetch_frappe_jobs(session, target_url, layers_tried)
        elif ats == "taleo_html":
            raw_jobs, err = await fetch_taleo_html(curl_session, target_url, layers_tried)
        elif ats == "google_careers" or "google.com/about/careers/applications" in target_url.lower():
            ats = "google_careers"
            raw_jobs, err = await fetch_google_careers(session, curl_session, target_url, layers_tried, meta)
        elif ats == "apple_jobs":
            raw_jobs, err = await fetch_apple_jobs(session, curl_session, target_url, layers_tried, meta)
        elif ats == "ultipro":
            raw_jobs, err = await fetch_ultipro(session, curl_session, target_url, layers_tried, meta)
        elif ats == "xhr_api":
            raw_jobs, err = await fetch_xhr_api(session, curl_session, cached, layers_tried, meta)
        elif ats == "playwright_dom" or cached.get("playwright_required"):
            raw_jobs, err = await fetch_playwright_dom(browser, target_url, layers_tried)
            ats = "playwright_dom"
        elif ats == "sitemap":
            raw_jobs = await fetch_sitemap_jobs(session, curl_session, target_url, layers_tried, meta)
        else:
            # Layer 2: HTML + JSON-LD
            st, ct, body, hdrs, f_url = await http_req(
                session, "GET", target_url, "aiohttp_html", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15, connect=5, sock_read=10), ssl=False
            )
            last_status, last_ct, last_body, hdrs_hint, final_url = st, ct, body, hdrs, f_url

            # Layer 3: curl_cffi retry on 403 or TLS/connection error
            if st == 403 or st is None:
                t0 = time.monotonic()
                try:
                    c_resp = await curl_session.get(target_url, timeout=15, allow_redirects=True)
                    c_body = c_resp.content
                    c_ct = c_resp.headers.get("content-type", "")
                    layers_tried.append(
                        {
                            "layer": "curl_cffi",
                            "status": c_resp.status_code,
                            "error_type": None if c_resp.status_code < 400 else f"HTTP_{c_resp.status_code}",
                            "error_msg": None if c_resp.status_code < 400 else safe_snippet(c_body, c_ct, 200),
                            "elapsed_ms": int((time.monotonic() - t0) * 1000),
                            "content_type": c_ct[:80],
                            "body_bytes": len(c_body),
                            "body_snippet": safe_snippet(c_body, c_ct, 250),
                        }
                    )
                    if c_resp.status_code == 200:
                        st, ct, body, final_url = 200, c_ct, c_body, str(c_resp.url)
                        last_status, last_ct, last_body = st, ct, body
                except Exception as exc:
                    layers_tried.append(
                        {
                            "layer": "curl_cffi",
                            "status": None,
                            "error_type": type(exc).__name__,
                            "error_msg": str(exc).replace("\n", " ")[:200],
                            "elapsed_ms": int((time.monotonic() - t0) * 1000),
                            "content_type": "",
                            "body_bytes": 0,
                            "body_snippet": "",
                        }
                    )

            if st == 200 and "html" in ct.lower():
                html_text = body.decode("utf-8", errors="ignore")
                raw_jobs = parse_json_ld(html_text, final_url)
                if raw_jobs:
                    ats = "json_ld"
                else:
                    raw_jobs = parse_html_links(html_text, final_url, orig_url)
                    if not raw_jobs and company not in KNOWN_WATCHLIST_REASONS:
                        bot_block = any(m in html_text for m in ("Technical Difficulties", "Client Challenge", "Vercel Security Checkpoint", "Pardon Our Interruption"))
                        if not bot_block:
                            raw_jobs = await fetch_sitemap_jobs(session, curl_session, final_url, layers_tried, meta)
                            if raw_jobs:
                                ats = "sitemap"
            elif st != 200:
                err = f"HTTP {st}" if st else (layers_tried[-1].get("error_type") or "RequestError")
      except Exception as exc:
        err = f"{type(exc).__name__}: {exc}"[:200]
        layers_tried.append({
            "layer": ats or "unknown", "status": None,
            "error_type": type(exc).__name__, "error_msg": err,
            "elapsed_ms": int((time.monotonic() - t0_comp) * 1000),
            "content_type": "", "body_bytes": 0, "body_snippet": "",
        })
      finally:
        if own_future is not None and not own_future.done():
            own_future.set_result((ats, [dict(x) for x in raw_jobs], err, {**meta}, list(layers_tried), final_url))

    raw_jobs = filter_junk_jobs(raw_jobs)

    # Detail-page location lookup for role-matched jobs with empty location (skip Workday HTML URLs — already queried via CXS)
    loc_detail_fetches = 0
    for j in raw_jobs:
        if loc_detail_fetches >= 15:
            break
        title, jurl, jloc = j["title"], j["url"], j.get("location", "")
        if (
            (is_target_role(title) or j.get("_bare_tech_ok"))
            and not jloc.strip()
            and not INDIA_RE.search(jurl)
            and not NON_INDIA_URL_SLUG_RE.search(jurl)
            and "myworkdayjobs.com" not in jurl.lower()
            and jurl.startswith("http")
        ):
            loc_detail_fetches += 1
            meta["detail_fetches_made"] = meta.get("detail_fetches_made", 0) + 1
            dst, _, dbody, _, _ = await http_req(
                session, "GET", jurl, "job_detail_loc", layers_tried, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=10), ssl=False
            )
            if dst == 200 and dbody:
                dtext = dbody.decode("utf-8", "ignore")
                ld_list = parse_json_ld(dtext, jurl)
                if ld_list and ld_list[0].get("location"):
                    j["location"] = ld_list[0]["location"]
                else:
                    vis = BeautifulSoup(dtext, "html.parser").get_text(" ", strip=True)[:5000]
                    m_ind = INDIA_RE.search(vis)
                    if m_ind:
                        j["location"] = m_ind.group(0)
                    else:
                        m_for = NON_INDIA_REGION_RE.search(vis)
                        if m_for:
                            j["location"] = m_for.group(0)

    non_empty_board_locs = [j.get("location", "") for j in raw_jobs if (j.get("location") or "").strip()]
    india_board_locs = sum(1 for l in non_empty_board_locs if INDIA_RE.search(l) or COUNTRY_IN_RE.search(l))
    board_india_domiciled = urllib.parse.urlparse(target_url).netloc.lower().endswith(".in") or (
        len(non_empty_board_locs) >= 2 and india_board_locs / len(non_empty_board_locs) >= 0.8
    )

    matched = []
    passed_role = 0
    passed_loc = 0
    dropped_phd = 0
    dropped_domain = 0
    dropped_loc = 0
    for j in raw_jobs:
        raw_t = j["title"]
        if not (j.get("location") or "").strip() and ("nexviatechnologies.in" in j["url"].lower() or raw_t.endswith("→")):
            if re.search(r"\bvirtual(?:\s*\(online\))?\b", raw_t, re.I):
                j["location"] = "Virtual (Online)"
            elif re.search(r"\bremote\b", raw_t, re.I):
                j["location"] = "Remote"
        j["title"] = clean_card_title(raw_t, j["url"])
        title, jurl, jloc = j["title"], j["url"], j.get("location", "")
        if EXCLUDE_PHD and (PHD_ONLY_RE.search(title) or PHD_ONLY_RE.search(jurl)) and not re.search(r"\b(b\.?tech|bachelor|undergrad)\b", title, re.I):
            dropped_phd += 1
            logger.log_near_miss({"company": company, "title": title, "location": jloc, "url": jurl, "layer": ats, "reason": "excluded_degree_phd"})
            continue
        role_ok = is_target_role(title, company=company) or bool(j.get("_bare_tech_ok"))
        if role_ok:
            passed_role += 1
        loc_ok = is_target_location(jloc, jurl, title, india_domiciled=board_india_domiciled)
        if loc_ok:
            passed_loc += 1
        if role_ok and loc_ok:
            clean_j = {k: v for k, v in j.items() if not k.startswith("_")}
            matched.append({**clean_j, "company": company, "ctc": ctc})
        elif LEVEL_RE.search(normalize_role_text(title)) and INDIA_RE.search(f"{jloc} {jurl}") and not role_ok:
            dropped_domain += 1
            logger.log_near_miss({"company": company, "title": title, "location": jloc, "url": jurl, "layer": ats, "reason": "excluded_domain_or_keyword"})
        elif role_ok and not loc_ok:
            dropped_loc += 1
            logger.log_near_miss({"company": company, "title": title, "location": jloc, "url": jurl, "layer": ats, "reason": "location_rejected"})

    if not raw_jobs and meta.get("stop_reason") in ("exhausted", "truncated_by_error", "truncated_by_cap"):
        meta["stop_reason"] = (
            "bot_blocked" if "linkedin" in err.lower()
            else ("empty_page" if err == "valid_empty_board" or not err else "error")
        )

    primary_attempts = [l for l in layers_tried if l.get("layer") not in ("job_detail_loc", "ats_oraclecloud_detail", "sitemap_job_page")]
    if meta.get("stop_reason") == "rate_limited":
        eff_status = 429
    elif last_status == 200 or (raw_jobs and any(l.get("status") == 200 for l in primary_attempts)):
        eff_status = 200
    else:
        eff_status = (primary_attempts[-1].get("status") if primary_attempts else (layers_tried[-1].get("status") if layers_tried else None))
    logger.log_trace({
        "company": company, "original_url": orig_url, "request_url": target_url, "final_url": final_url,
        "winning_layer": ats if raw_jobs else "none",
        "effective_http_status": eff_status,
        "elapsed_total_ms": int((time.monotonic() - t0_comp) * 1000),
        "pagination": {**meta, "raw_unique_jobs": len(raw_jobs)},
        "filter_funnel": {
            "passed_role_regex": passed_role,
            "passed_india_or_remote": passed_loc,
            "final_matched": len(matched),
            "dropped_excluded_phd": dropped_phd,
            "dropped_non_tech_or_exclude": dropped_domain,
            "dropped_non_india_location": dropped_loc,
        },
        "samples": {"matched_titles": [m["title"] for m in matched[:3]], "raw_sample_titles": [j["title"] for j in raw_jobs[:3]]},
    })

    if err or len(raw_jobs) == 0:
        if "board_disabled" in err:
            outcome = "board_disabled"
        elif company in KNOWN_WATCHLIST_REASONS:
            outcome = "manual_watchlist"
        else:
            outcome = "error" if err else "zero_raw_jobs"
        js_shell = detect_js_shell(last_status, last_body, last_ct)
        last_snip = layers_tried[-1].get("body_snippet", "") if layers_tried else ""
        primary_st = layers_tried[0].get("status") if layers_tried else None
        logger.log(
            {
                "company": company,
                "original_url": orig_url,
                "final_url": final_url,
                "redirected": final_url.rstrip("/") != orig_url.rstrip("/"),
                "domain": urllib.parse.urlparse(final_url).netloc.lower(),
                "detected_ats": ats,
                "outcome": outcome,
                "primary_status": primary_st,
                "category": classify_category(layers_tried[:1] if primary_st == 200 else layers_tried, js_shell, outcome),
                "waf_hint": detect_waf_hint(last_status, hdrs_hint, last_snip),
                "layers_tried": layers_tried,
                "headers_hint": hdrs_hint,
                "js_shell_hint": js_shell,
                "embedded_domains": extract_embedded_domains(last_body),
            }
        )

    return (
        company,
        (ats if len(raw_jobs) > 0 else ats if ats in ("smartrecruiters", "eightfold") else ""),
        len(raw_jobs),
        matched,
        err,
        raw_jobs[:2],
        target_url,
        bool(cached.get("playwright_required") or ats == "playwright_dom"),
    )


async def send_telegram_text(session: aiohttp.ClientSession, bot_token: str, chat_id: str, text: str) -> None:
    """Send a single HTML-formatted Telegram message with retry on transient network errors."""
    api_url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
    payload = {
        "chat_id": chat_id,
        "text": text[:4096],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    for attempt in range(3):
        try:
            async with session.post(api_url, json=payload) as resp:
                if resp.status != 200:
                    print(f"[WARN] Telegram API returned {resp.status}: {await resp.text()}")
                return
        except (aiohttp.ClientError, asyncio.TimeoutError) as e:
            if attempt < 2:
                await asyncio.sleep(1 + attempt * 2)
            else:
                print(f"[WARN] Telegram send failed after 3 attempts: {e}")


async def send_telegram_alert(
    session: aiohttp.ClientSession, bot_token: str, chat_id: str, jobs: List[Dict[str, str]]
) -> None:
    grouped: Dict[Tuple[str, str], List[Dict[str, str]]] = {}
    for j in jobs:
        grouped.setdefault((j["company"], j["title"]), []).append(j)

    entries = []
    for (comp, title), grp in grouped.items():
        first = grp[0]
        comp_esc = html.escape(comp)
        title_esc = html.escape(title)
        url_esc = html.escape(first["url"], quote=True)
        tag_part = f" {html.escape(first['source_tag'])}" if first.get("source_tag") else ""
        ctc_part = f" ({html.escape(first['ctc'])})" if first.get("ctc") else ""
        loc_part = f" — 📍 {html.escape(first['location'])}" if first.get("location") else ""
        count_part = f" ({len(grp)} openings)" if len(grp) > 1 else ""
        entries.append(f'• <b>{comp_esc}</b>{tag_part}{ctc_part}\n  <a href="{url_esc}">{title_esc}</a>{loc_part}{count_part}')

    batch_size = 10
    api_url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
    for i in range(0, min(len(entries), 50), batch_size):
        batch = entries[i : i + batch_size]
        lines = [f"🚨 <b>{len(jobs)} New Entry-Level / Intern Roles Found</b>\n"] if i == 0 else []
        lines.extend(batch)
        payload = {
            "chat_id": chat_id,
            "text": "\n".join(lines)[:4096],
            "parse_mode": "HTML",
            "disable_web_page_preview": True,
        }
        async with session.post(api_url, json=payload) as resp:
            if resp.status != 200:
                print(f"[WARN] Telegram API returned {resp.status}: {await resp.text()}")
        await asyncio.sleep(1)


async def main() -> None:
    parser = argparse.ArgumentParser(description="Check company career pages for new roles.")
    parser.add_argument("--limit", type=int, default=0, help="Limit number of companies (for testing).")
    parser.add_argument("--local", action="store_true", help="Use local companies.xlsx instead of downloading.")
    parser.add_argument("--dry-run", action="store_true", help="Do not send alerts or update seen_jobs.json.")
    parser.add_argument("--seed", action="store_true", help="Record current jobs in seen_jobs.json without alerting.")
    parser.add_argument("--skip-aggregators", action="store_true", help="Skip isolated public job boards & aggregators module.")
    parser.add_argument("--test-telegram", action="store_true", help="Send one synthetic Telegram test alert and exit.")
    args = parser.parse_args()

    env_file = Path(".env")
    if env_file.exists():
        for raw_line in env_file.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))

    if args.test_telegram:
        bot_token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
        chat_id = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
        if not bot_token or not chat_id:
            print("[WARN] TELEGRAM_BOT_TOKEN or TELEGRAM_CHAT_ID not set; cannot send live Telegram test.")
            return
        async with aiohttp.ClientSession() as tg_sess:
            await send_telegram_alert(
                tg_sess,
                bot_token,
                chat_id,
                [{"company": "Job Searcher Test", "ctc": "Verification", "title": "Synthetic Telegram Alert Check (Safe to Ignore)", "url": "https://github.com", "location": "India"}],
            )
            print("[PASS] Synthetic Telegram test alert sent.")
        return

    t_start = time.monotonic()
    logger = FailureLogger()
    try:
        ats_raw = json.loads(ATS_CACHE_FILE.read_text(encoding="utf-8")) if ATS_CACHE_FILE.exists() else {}
        ats_cache = {k.strip().casefold(): v for k, v in ats_raw.items()}
        overrides_file = Path("url_overrides.json")
        if overrides_file.exists():
            ov_raw = json.loads(overrides_file.read_text(encoding="utf-8"))
            for k, v in ov_raw.items():
                ats_cache[k.strip().casefold()] = v
        connector = aiohttp.TCPConnector(limit=30)
        async with aiohttp.ClientSession(
            connector=connector, max_line_size=65536, max_field_size=65536
        ) as session, CurlAsyncSession(impersonate="chrome", max_clients=60) as curl_session:
            if not args.local:
                await download_sheet(session, LOCAL_XLSX_FILE)

            companies = load_companies_from_xlsx(LOCAL_XLSX_FILE)
            if args.limit > 0:
                companies = companies[: args.limit]
            print(f"[INFO] Checking {len(companies)} companies (ATS cache: {len(ats_cache)} entries)...")

            browser = None
            pw_cm = None
            try:
                from playwright.async_api import async_playwright
                pw_cm = async_playwright()
                p_obj = await pw_cm.__aenter__()
                browser = await p_obj.chromium.launch(headless=True)
            except Exception:
                browser = None

            sem = asyncio.Semaphore(16)
            shared_cache: Dict[Tuple[str, str, str], asyncio.Future] = {}
            done_cnt = 0
            total_cnt = len(companies)

            async def wrapped_check(item):
                nonlocal done_cnt
                res = await check_company(sem, session, curl_session, item, ats_cache, logger, browser, shared_cache)
                done_cnt += 1
                return res

            async def heartbeat():
                while done_cnt < total_cnt:
                    await asyncio.sleep(30)
                    print(f"[{int(time.monotonic() - t_start)}s] {done_cnt}/{total_cnt} done | raw={sum(len(r.get('samples',{}).get('raw_sample_titles',[])) for r in logger.all_records)}+", flush=True)

            hb_task = asyncio.create_task(heartbeat())
            try:
                results = await asyncio.wait_for(asyncio.gather(*(wrapped_check(item) for item in companies)), timeout=1200)
            finally:
                hb_task.cancel()
            if browser:
                await browser.close()
            if pw_cm:
                await pw_cm.__aexit__(None, None, None)

            all_matches: List[Dict[str, str]] = []
            layer_counts: Counter = Counter()
            canonical_counts: Counter = Counter()
            succeeded_india = 0
            browser_required_count = 0
            curr_counts: Dict[str, int] = {}

            tracker_file = Path("reports/unknown_212_tracker.csv")
            needs_search_set = set()
            if tracker_file.exists():
                for tr in csv.DictReader(tracker_file.open("r", encoding="utf-8")):
                    if tr.get("status") == "needs_web_search":
                        needs_search_set.add(tr["company"].strip().casefold())

            fail_info = {r.get("company"): r for r in logger.records if r.get("company")}
            reports_dir = Path("reports")
            reports_dir.mkdir(parents=True, exist_ok=True)
            with (reports_dir / "health_report.csv").open("w", newline="", encoding="utf-8") as hfp:
                writer = csv.writer(hfp)
                writer.writerow([
                    "company", "status", "layer", "browser_required", "raw_jobs_count",
                    "india_matches_count", "sample_title_1", "sample_title_2",
                    "sample_url", "error_short",
                ])
                for comp, ats_layer, raw_cnt, matched, err, samples, t_url, b_req in results:
                    curr_counts[comp] = raw_cnt
                    if b_req:
                        browser_required_count += 1
                    frec = fail_info.get(comp, {})
                    fcat = frec.get("category", "")
                    fwaf = frec.get("waf_hint", "none")
                    fp_st = frec.get("primary_status")
                    flayers = frec.get("layers_tried") or [{}]
                    primary_layers = [l for l in flayers if l.get("layer") not in ("sitemap", "sitemap_child", "sitemap_job_page")]
                    p_statuses = {l.get("status") for l in primary_layers if l.get("status") is not None}
                    if fp_st is not None:
                        p_statuses.add(fp_st)
                    p_snip = " ".join(str(l.get("body_snippet") or "") for l in primary_layers).lower()
                    fsnip = " ".join(str(l.get("body_snippet") or "") for l in flayers).lower()
                    if raw_cnt > 0:
                        layer_counts[ats_layer or "unknown"] += 1
                        if ats_layer == "playwright_dom":
                            status = "verified_playwright_dom"
                        elif ats_layer in ("unknown", ""):
                            status = "clean_html"
                        else:
                            status = "verified_api_or_feed"
                    elif comp in KNOWN_WATCHLIST_REASONS and "zoho_board_disabled" not in KNOWN_WATCHLIST_REASONS[comp] and "board_disabled" not in err:
                        status = "manual_watchlist"
                    elif (
                        "board_disabled" in err
                        or (404 in p_statuses and 200 not in p_statuses)
                        or (410 in p_statuses and 200 not in p_statuses)
                        or (200 not in p_statuses and any(x in err for x in ("HTTP 404", "HTTP 410")))
                        or any(x in p_snip for x in (
                            "joblist has been removed", "resource is no longer available",
                            "requested resource is no longer available", "specified url is inaccessible",
                            "page not found", "404 not found", "requested page could not be found", "404 skip to content",
                        ))
                    ):
                        status = "board_disabled"
                    elif err == "valid_empty_board" or (ats_layer in ("smartrecruiters", "eightfold") and not err):
                        status = "valid_empty_board"
                    elif (
                        comp in KNOWN_WATCHLIST_REASONS
                        or fcat in ("http_403", "http_5xx", "timeout", "linkedin_999")
                        or fwaf in ("cloudflare", "akamai", "imperva", "datadome", "vercel_checkpoint", "captcha_turnstile")
                        or 403 in p_statuses
                        or 406 in p_statuses
                        or 500 in p_statuses
                        or (200 in p_statuses and (404 in {l.get("status") for l in flayers} or "loginflowrequired" in t_url.lower()))
                        or "loginflowrequired" in t_url.lower()
                        or any(x in err for x in ("HTTP 403", "HTTP 406", "HTTP 500", "Timeout", "linkedin_999"))
                        or any(x in fsnip for x in (
                            "unplanned outage", "technical difficulties", "careers-downtime",
                            "access denied", "vercel security checkpoint", "client challenge",
                            "406 not acceptable", "an error occurred in tee", "unauthenticated",
                            "skip to main content redirecting...",
                        ))
                    ):
                        status = "manual_watchlist"
                    elif comp in ("Qlik", "Twilio") and not err:
                        status = "valid_empty_for_interns"
                    elif comp.strip().casefold() in needs_search_set and not err:
                        status = "needs_web_search"
                    else:
                        status = "actionable_failures"

                    canonical_counts[status] += 1
                    if matched:
                        succeeded_india += 1
                    all_matches.extend(matched)
                    t1 = samples[0]["title"] if len(samples) > 0 else ""
                    t2 = samples[1]["title"] if len(samples) > 1 else ""
                    s_url = samples[0]["url"] if len(samples) > 0 else t_url
                    writer.writerow([comp, status, ats_layer or "unknown", b_req, raw_cnt, len(matched), t1, t2, s_url, err[:120]])

            prev_file = Path("prev_counts.json")
            if prev_file.exists():
                prev_counts = json.loads(prev_file.read_text(encoding="utf-8"))
                drops = [c for c, prev in prev_counts.items() if prev >= 5 and curr_counts.get(c, 0) == 0]
                if drops:
                    print(f"[WARN] Drift detected: {len(drops)} companies dropped from >=5 raw jobs to 0: {drops[:10]}")
            prev_file.write_text(json.dumps(curr_counts, indent=2), encoding="utf-8")

            manual_watchlist = dict(KNOWN_WATCHLIST_REASONS)
            for r in logger.records:
                if r.get("category") in ("http_403", "http_404", "dns_connect", "linkedin_999") or r.get("waf_hint") in (
                    "cloudflare", "akamai", "imperva", "datadome", "captcha_turnstile"
                ):
                    manual_watchlist.setdefault(r["company"], f"{r.get('category')}:{r.get('waf_hint')}:{r.get('final_url')}")
            MANUAL_WATCHLIST_FILE.write_text(json.dumps(manual_watchlist, indent=2), encoding="utf-8")

            logger.write_summary(
                total_companies=len(companies),
                canonical_counts=canonical_counts,
                layer_counts=layer_counts,
                browser_required_count=browser_required_count,
                succeeded_india=succeeded_india,
                runtime_sec=time.monotonic() - t_start,
            )

            for job in all_matches:
                job.setdefault("source", "direct")

            seen = set(json.loads(SEEN_JOBS_FILE.read_text(encoding="utf-8"))) if SEEN_JOBS_FILE.exists() else set()

            # Part B & C: Isolated public job boards & aggregators (direct ATS always takes priority)
            agg_traces: List[Dict[str, Any]] = []
            if not args.skip_aggregators and args.limit == 0:
                from aggregators import (
                    AGGREGATORS_TRACE_FILE,
                    normalize_company_norm,
                    normalize_title_norm,
                    run_aggregators,
                )

                agg_filters = {
                    "is_target_role": is_target_role,
                    "is_target_location": is_target_location,
                    "PHD_ONLY_RE": PHD_ONLY_RE,
                    "EXCLUDE_PHD": EXCLUDE_PHD,
                    "NON_INDIA_REGION_RE": NON_INDIA_REGION_RE,
                }
                try:
                    agg_jobs, agg_traces = await run_aggregators(agg_filters)
                except Exception as exc:
                    print(f"[WARN] Aggregators failed safely: {exc}")
                    agg_jobs, agg_traces = [], []

                seen_pairs = {(normalize_company_norm(m["company"]), normalize_title_norm(m["title"])) for m in all_matches}
                seen_ids = {make_job_id(m["title"], m["url"]) for m in all_matches}
                new_by_src: Counter = Counter()
                for aj in agg_jobs:
                    pair = (normalize_company_norm(aj["company"]), normalize_title_norm(aj["title"]))
                    jid = make_job_id(aj["title"], aj["url"])
                    if pair in seen_pairs or jid in seen_ids:
                        continue
                    seen_pairs.add(pair)
                    seen_ids.add(jid)
                    all_matches.append(aj)
                    if jid not in seen:
                        new_by_src[aj.get("source", "")] += 1
                for tr in agg_traces:
                    tr["final_new_matches"] = new_by_src.get(tr.get("source", ""), 0)
                if agg_traces:
                    with AGGREGATORS_TRACE_FILE.open("w", encoding="utf-8") as afp:
                        for tr in agg_traces:
                            afp.write(json.dumps(tr, ensure_ascii=False) + "\n")

            from leads_excel import _norm_title_for_dedup, filter_qualified_jobs, update_leads_excel
            raw_new_jobs = []
            seen_run = set(seen)
            for job in all_matches:
                job_id = make_job_id(job["title"], job["url"])
                pair_id = f"pair:{job['company'].strip().lower()}|{_norm_title_for_dedup(job['title'])}"
                if job_id not in seen_run and pair_id not in seen_run:
                    raw_new_jobs.append(job)
                seen_run.add(job_id)
                seen_run.add(pair_id)

            new_jobs = filter_qualified_jobs(raw_new_jobs)

            (reports_dir / "latest_matches.json").write_text(json.dumps(new_jobs, indent=2), encoding="utf-8")
            print(f"[INFO] Matched India/Remote roles: {len(all_matches)} | Raw New: {len(raw_new_jobs)} | Qualified (>=8 LPA): {len(new_jobs)}")

            if args.dry_run:
                for j in new_jobs:
                    tag_str = f" {j['source_tag']}" if j.get("source_tag") else ""
                    ctc_str = f" ({j['ctc']})" if j.get("ctc") else ""
                    print(f"  - {j['company']}{tag_str}{ctc_str}: {j['title']} [{j['location']}] ({j['url']})")
                return

            total_excel = update_leads_excel(all_matches)
            print(f"[INFO] Updated job_leads.xlsx ({total_excel} total rows)")

            if not args.seed:
                bot_token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
                chat_id = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
                if bot_token and chat_id:
                    if new_jobs:
                        await send_telegram_alert(session, bot_token, chat_id, new_jobs)
                    else:
                        boards_ok = sum(
                            canonical_counts.get(k, 0)
                            for k in ("verified_api_or_feed", "verified_playwright_dom", "clean_html", "valid_empty_board", "valid_empty_for_interns")
                        )
                        ok_sites = [t.get("source", "") for t in agg_traces if t.get("status") == "ok"]
                        blocked_sites = [f"{t.get('source', '')} ({t.get('note') or t.get('status')})" for t in agg_traces if t.get("status") != "ok"]
                        filtered_note = f" ({len(raw_new_jobs)} filtered as &lt;8 LPA/duplicate)" if raw_new_jobs else ""
                        sites_line = f"• Job sites ({len(ok_sites)}/{len(agg_traces)} ok): {html.escape(', '.join(ok_sites) or 'none')}"
                        if blocked_sites:
                            sites_line += f"\n• Blocked/WAF ({len(blocked_sites)}): {html.escape(', '.join(blocked_sites))}"
                        await send_telegram_text(
                            session,
                            bot_token,
                            chat_id,
                            f"✅ <b>Job Watcher Scan Complete</b>\n"
                            f"• Checked <b>{len(companies)}</b> companies (<b>{boards_ok}</b> active boards).\n"
                            f"{sites_line}\n"
                            f"• Found <b>0</b> new &gt;= 8 LPA openings for you{filtered_note}.",
                        )
                    warn_lines = []
                    if WORKDAY_BREAKER_TRIPPED:
                        warn_lines.append("• Workday circuit breaker tripped (Cloudflare/429)")
                    wd_429s = [r.get("company") for r in logger.all_records if r.get("effective_http_status") == 429 and r.get("winning_layer") == "workday"]
                    if wd_429s:
                        warn_lines.append(f"• Workday HTTP 429 on {len(wd_429s)} board(s): {html.escape(', '.join(wd_429s[:5]))}")
                    agg_rl = [t.get("source") for t in agg_traces if t.get("status") == "rate_limited"]
                    if agg_rl:
                        warn_lines.append(f"• Aggregator rate-limited: {html.escape(', '.join(agg_rl))}")
                    if warn_lines:
                        await send_telegram_text(session, bot_token, chat_id, "⚠️ <b>Job Watcher Warning</b>\n" + "\n".join(warn_lines))
                elif new_jobs:
                    print("[WARN] TELEGRAM_BOT_TOKEN or TELEGRAM_CHAT_ID not set.")

            SEEN_JOBS_FILE.write_text(json.dumps(sorted(seen_run), indent=2), encoding="utf-8")
        await asyncio.sleep(0.25)
    except Exception as exc:
        bot_token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
        chat_id = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
        if bot_token and chat_id and not args.dry_run:
            try:
                async with aiohttp.ClientSession() as err_sess:
                    await send_telegram_text(err_sess, bot_token, chat_id, f"❌ <b>Job Watcher Crashed</b>\n<code>{html.escape(f'{type(exc).__name__}: {exc}'[:500])}</code>")
            except Exception:
                pass
        raise
    finally:
        logger.close()


if __name__ == "__main__":
    asyncio.run(main())
