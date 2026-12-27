"""
Isolated public job boards & startup aggregators module.
Fetches India/Remote tech intern & entry-level roles from verified public APIs/HTML boards
with strict anti-spam/stipend filtering, rate-limit circuit breakers, and separate trace logging.
"""

import asyncio
import html as htmllib
import json
import os
import random
import re
import time
import urllib.parse
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from bs4 import BeautifulSoup
from curl_cffi.requests import AsyncSession as CurlAsyncSession

AGGREGATORS_TRACE_FILE = Path("logs") / "aggregators_trace.jsonl"
MIN_AGGREGATOR_STIPEND_INR = int(os.environ.get("MIN_AGGREGATOR_STIPEND_INR", "10000"))

SPAM_TEXT_RE = re.compile(
    r"\b(unpaid|performance[- ]?based|commission|training\s*(?:program|internship)?|"
    r"course|pay\s+to\s+intern|campus\s+ambassador|certificate\s+only|"
    r"zero\s+stipend|no\s+stipend|volunteer|hackathon|quiz|case\s+study|competition|"
    r"project\s+guidance|bootcamp|job\s+guarantee|placement\s+assistance|"
    r"mentor|data\s+mapping|manual\s+qa)\b",
    re.IGNORECASE,
)

SOURCE_TAGS = {
    "unstop": "[Unstop]",
    "yc_jobs": "[YC]",
    "vc_boards": "[VC Board]",
    "internshala": "[Internshala]",
    "internhire": "[Internhire]",
    "linkedin_guest": "[LinkedIn]",
    "indeed": "[Indeed]",
    "glassdoor": "[Glassdoor]",
    "wellfound": "[Wellfound]",
    "naukri": "[Naukri]",
}


def normalize_company_norm(company: str) -> str:
    """Normalize company name for cross-source deduplication against direct ATS companies."""
    c = re.sub(r"\([^)]*\)", " ", company or "")
    c = re.sub(
        r"\b(private\s+limited|pvt\.?\s*ltd\.?|limited|ltd\.?|inc\.?|llc|corp\.?|"
        r"corporation|technologies|technology|solutions|india|software|labs|systems)\b",
        " ",
        c,
        flags=re.IGNORECASE,
    )
    c = re.sub(r"[^a-z0-9]+", " ", c.lower()).strip()
    return c


def normalize_title_norm(title: str) -> str:
    """Normalize job title for cross-source deduplication."""
    t = re.sub(r"\[[^\]]*\]|\([^)]*\)", " ", title or "")
    t = re.sub(r"[^a-z0-9]+", " ", t.lower()).strip()
    return t


def parse_stipend_inr(text: str) -> Optional[int]:
    """Parse monthly stipend amount in INR from strings like 'Rs 15,000 /month' or '5,000 - 15,000'. Returns min monthly value if found."""
    if not text:
        return None
    low = text.lower()
    if any(k in low for k in ("unpaid", "performance", "commission", "not disclosed", "competitive")):
        return 0 if "unpaid" in low else None
    nums = [int(n.replace(",", "")) for n in re.findall(r"\d[\d,]{2,6}", text)]
    if not nums:
        return None
    val = min(nums)
    if "year" in low or "annum" in low or "lpa" in low:
        return val // 12
    if "week" in low:
        return val * 4
    return val


def is_clean_aggregator_job(
    title: str,
    company: str,
    location: str,
    url: str,
    stipend_text: str,
    stipend_inr: Optional[int],
    filters: Dict[str, Any],
    india_domiciled: bool = False,
) -> Tuple[bool, bool, str]:
    """
    Validate against job_watcher role/location filters + aggregator anti-spam & stipend floor.
    Returns (passed_role_loc, passed_anti_spam, reason).
    """
    is_target_role = filters["is_target_role"]
    is_target_location = filters["is_target_location"]
    PHD_ONLY_RE = filters["PHD_ONLY_RE"]
    EXCLUDE_PHD = filters["EXCLUDE_PHD"]

    if EXCLUDE_PHD and (PHD_ONLY_RE.search(title) or PHD_ONLY_RE.search(url)):
        return False, False, "phd_excluded"
    if not is_target_role(title, company=company):
        return False, False, "role_mismatch"
    if not is_target_location(location, url, title, india_domiciled=india_domiciled):
        return False, False, "location_mismatch"

    combined_spam = f"{title} {stipend_text} {company}"
    if SPAM_TEXT_RE.search(combined_spam):
        return True, False, "spam_keyword"

    if stipend_inr is not None and stipend_inr < MIN_AGGREGATOR_STIPEND_INR:
        return True, False, "below_stipend_floor"

    if stipend_inr is None:
        # Undisclosed stipend allowed only when company is clearly identifiable (not generic/empty)
        if not company or len(company.strip()) < 2 or company.strip().lower() in ("confidential", "undisclosed", "stealth", "hiring company", "na", "n/a"):
            return True, False, "unidentifiable_undisclosed_stipend"

    return True, True, "ok"


async def probe_unstop(s: CurlAsyncSession, filters: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    t0 = time.monotonic()
    raw_items: List[Dict[str, Any]] = []
    http_st = None
    for opp in ("internships", "jobs"):
        for page in (1, 2):
            u = f"https://unstop.com/api/public/opportunity/search-result?opportunity={opp}&per_page=50&page={page}"
            try:
                r = await s.get(u, headers={"Accept": "application/json"}, timeout=15)
                http_st = r.status_code
                if r.status_code in (403, 429):
                    return [], {
                        "source": "unstop", "status": "rate_limited" if r.status_code == 429 else "waf_or_auth_walled",
                        "http_status": r.status_code, "raw_jobs": len(raw_items),
                        "passed_role": 0, "passed_anti_spam": 0, "final_new_matches": 0,
                        "elapsed_ms": int((time.monotonic() - t0) * 1000), "note": f"HTTP {r.status_code}",
                    }
                if r.status_code != 200:
                    continue
                rows = ((r.json().get("data") or {}).get("data")) or []
                for x in rows:
                    if str(x.get("status", "")).upper() != "LIVE":
                        continue
                    jd = x.get("jobDetail") or {}
                    title = str(x.get("title") or "").strip()
                    org = str(((x.get("organisation") or {}).get("name")) or "").strip()
                    locs = jd.get("locations") or []
                    jtype = str(jd.get("type") or "").lower()
                    reg = str(x.get("region") or "").lower()
                    loc_str = ", ".join(str(l) for l in locs if l) if locs else ("Remote" if (jtype == "wfh" or reg == "online") else "India")
                    if "india" not in loc_str.lower() and locs and not filters["NON_INDIA_REGION_RE"].search(loc_str):
                        loc_str = f"{loc_str}, India"
                    paid_unpaid = str(jd.get("paid_unpaid") or "").lower()
                    min_s, max_s = jd.get("min_salary"), jd.get("max_salary")
                    pay_in = str(jd.get("pay_in") or "monthly").lower()
                    stip_inr = None
                    stip_str = ""
                    if paid_unpaid == "unpaid":
                        stip_inr = 0
                        stip_str = "Unpaid"
                    elif max_s or min_s:
                        val = int(min_s or max_s)
                        if pay_in in ("yearly", "annual", "annually", "year"):
                            val = val // 12
                        stip_inr = val
                        stip_str = f"INR {min_s or val}-{max_s or val}/{pay_in}"
                    pub_u = str(x.get("public_url") or "").lstrip("/")
                    raw_items.append({
                        "title": title, "company": org, "location": loc_str,
                        "url": f"https://unstop.com/{pub_u}" if pub_u else "https://unstop.com/internships",
                        "stipend": stip_str, "stipend_inr": stip_inr, "india_domiciled": True,
                    })
                await asyncio.sleep(0.3)
            except Exception as e:
                if not raw_items:
                    return [], {
                        "source": "unstop", "status": "waf_or_auth_walled", "http_status": http_st,
                        "raw_jobs": 0, "passed_role": 0, "passed_anti_spam": 0, "final_new_matches": 0,
                        "elapsed_ms": int((time.monotonic() - t0) * 1000), "note": f"{type(e).__name__}",
                    }
    return _filter_batch("unstop", raw_items, http_st, t0, filters)


async def probe_yc_jobs(s: CurlAsyncSession, filters: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    t0 = time.monotonic()
    raw_items: List[Dict[str, Any]] = []
    seen_u = set()
    http_st = None
    for yu in ("https://www.ycombinator.com/jobs", "https://www.ycombinator.com/jobs/role/software-engineer"):
        try:
            r = await s.get(yu, timeout=15)
            http_st = r.status_code
            if r.status_code != 200:
                continue
            m = re.search(r'data-page="([^"]+)"', r.text)
            if not m:
                continue
            props = (json.loads(htmllib.unescape(m.group(1))).get("props") or {})
            for j in props.get("jobPostings") or []:
                jurl = urllib.parse.urljoin("https://www.ycombinator.com", str(j.get("url") or ""))
                if not jurl or jurl in seen_u:
                    continue
                seen_u.add(jurl)
                sal = str(j.get("salaryRange") or "")
                raw_items.append({
                    "title": str(j.get("title") or "").strip(),
                    "company": str(j.get("companyName") or "").strip(),
                    "location": str(j.get("location") or "").strip(),
                    "url": jurl,
                    "stipend": sal,
                    "stipend_inr": parse_stipend_inr(sal) if ("₹" in sal or "inr" in sal.lower()) else None,
                    "india_domiciled": False,
                })
        except Exception:
            pass
    status_override = None if http_st == 200 else "waf_or_auth_walled"
    return _filter_batch("yc_jobs", raw_items, http_st, t0, filters, status_override=status_override)


async def probe_vc_boards(s: CurlAsyncSession, filters: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    t0 = time.monotonic()
    raw_items: List[Dict[str, Any]] = []
    seen_u = set()
    http_st = None
    notes = []

    # 1. Consider API boards: Peak XV & Lightspeed
    for label, base, board_id in [
        ("PeakXV", "https://careers.peakxv.com", "sequoia-capital-india"),
        ("Lightspeed", "https://jobs.lsvp.com", "lightspeed"),
    ]:
        try:
            r1 = await s.get(f"{base}/jobs", timeout=15)
            http_st = r1.status_code
            m_csrf = re.findall(r'"csrfToken"\s*:\s*"([^"]+)"', r1.text)
            if r1.status_code == 200 and m_csrf:
                r2 = await s.post(
                    f"{base}/api-boards/search-jobs",
                    json={"meta": {"size": 150}, "board": {"id": board_id, "isParent": True}, "query": {"internshipOnly": True}},
                    headers={"Content-Type": "application/json", "X-CSRF-Token": m_csrf[0], "Origin": base, "Referer": f"{base}/jobs"},
                    timeout=15,
                )
                http_st = r2.status_code
                if r2.status_code == 200:
                    jobs = r2.json().get("jobs") or []
                    notes.append(f"{label}:{len(jobs)}")
                    for j in jobs:
                        jurl = str(j.get("applyUrl") or j.get("url") or "").strip()
                        if not jurl or jurl in seen_u:
                            continue
                        seen_u.add(jurl)
                        locs = j.get("locations") or []
                        loc_str = ", ".join(str(l) for l in locs if l)
                        if not loc_str and j.get("remote"):
                            loc_str = "Remote"
                        raw_items.append({
                            "title": str(j.get("title") or "").strip(),
                            "company": str(j.get("companyName") or "").strip(),
                            "location": loc_str,
                            "url": jurl,
                            "stipend": "", "stipend_inr": None,
                            "india_domiciled": (label == "PeakXV"),
                        })
        except Exception as e:
            notes.append(f"{label}:{type(e).__name__}")

    # 2. Accel (Getro SSR __NEXT_DATA__)
    try:
        racc = await s.get("https://jobs.accel.com/jobs?locations=India", timeout=15)
        if racc.status_code == 200:
            nd_m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', racc.text, re.S)
            if nd_m:
                nd = json.loads(nd_m.group(1))
                found = (((nd.get("props") or {}).get("pageProps") or {}).get("initialState") or {}).get("jobs", {}).get("found") or []
                notes.append(f"Accel:{len(found)}")
                for j in found:
                    jurl = str(j.get("url") or "").strip()
                    if not jurl or jurl in seen_u:
                        continue
                    seen_u.add(jurl)
                    locs = j.get("locations") or j.get("searchableLocations") or []
                    raw_items.append({
                        "title": str(j.get("title") or "").strip(),
                        "company": str(((j.get("organization") or {}).get("name")) or "").strip(),
                        "location": ", ".join(str(l) for l in locs[:3] if l),
                        "url": jurl,
                        "stipend": "", "stipend_inr": None, "india_domiciled": False,
                    })
    except Exception as e:
        notes.append(f"Accel:{type(e).__name__}")

    return _filter_batch("vc_boards", raw_items, http_st, t0, filters, note=", ".join(notes))


async def probe_internshala(s: CurlAsyncSession, filters: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    t0 = time.monotonic()
    raw_items: List[Dict[str, Any]] = []
    seen_u = set()
    http_st = None
    urls = [
        "https://internshala.com/internships/computer-science,software-development,web-development,machine-learning,data-science-internship/",
        "https://internshala.com/internships/computer-science,software-development,web-development,machine-learning,data-science-internship/page-2/",
    ]
    for iu in urls:
        try:
            r = await s.get(iu, timeout=15)
            http_st = r.status_code
            if r.status_code in (403, 429) or "just a moment" in r.text.lower():
                return [], {
                    "source": "internshala", "status": "rate_limited" if r.status_code == 429 else "waf_or_auth_walled",
                    "http_status": r.status_code, "raw_jobs": len(raw_items),
                    "passed_role": 0, "passed_anti_spam": 0, "final_new_matches": 0,
                    "elapsed_ms": int((time.monotonic() - t0) * 1000), "note": f"HTTP {r.status_code}",
                }
            if r.status_code != 200:
                continue
            soup = BeautifulSoup(r.text, "html.parser")
            for c in soup.select(".individual_internship"):
                t_el = c.select_one("h3.job-internship-name, a.job-title-href")
                co_el = c.select_one(".company-name")
                loc_el = c.select_one(".locations a, .location_link, #location_names")
                st_el = c.select_one(".stipend")
                a_el = c.select_one("a.job-title-href") or t_el
                title = " ".join(t_el.get_text(" ", strip=True).split()) if t_el else ""
                if title and not re.search(r"\b(intern|internship|trainee|apprentice)\b", title, re.I):
                    title = f"{title} Intern"
                href = a_el.get("href", "") if a_el else ""
                jurl = urllib.parse.urljoin("https://internshala.com", href.split("?")[0]) if href else ""
                if not title or not jurl or jurl in seen_u:
                    continue
                seen_u.add(jurl)
                loc = " ".join(loc_el.get_text(" ", strip=True).split()) if loc_el else "India"
                if re.search(r"work from home|virtual", loc, re.I):
                    loc = "Remote, India"
                elif "india" not in loc.lower() and not filters["NON_INDIA_REGION_RE"].search(loc):
                    loc = f"{loc}, India"
                stip_txt = " ".join(st_el.get_text(" ", strip=True).split()) if st_el else ""
                raw_items.append({
                    "title": title,
                    "company": " ".join(co_el.get_text(" ", strip=True).split()) if co_el else "",
                    "location": loc,
                    "url": jurl,
                    "stipend": stip_txt,
                    "stipend_inr": parse_stipend_inr(stip_txt),
                    "india_domiciled": True,
                })
            await asyncio.sleep(0.4)
        except Exception as e:
            if not raw_items:
                return [], {
                    "source": "internshala", "status": "waf_or_auth_walled", "http_status": http_st,
                    "raw_jobs": 0, "passed_role": 0, "passed_anti_spam": 0, "final_new_matches": 0,
                    "elapsed_ms": int((time.monotonic() - t0) * 1000), "note": type(e).__name__,
                }
    return _filter_batch("internshala", raw_items, http_st, t0, filters)


async def probe_linkedin_guest(s: CurlAsyncSession, filters: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    t0 = time.monotonic()
    raw_items: List[Dict[str, Any]] = []
    seen_u = set()
    http_st = None
    tpr = "r86400" if os.environ.get("GITHUB_ACTIONS", "").lower() == "true" else "r604800"
    watchlist_names = []
    wl_path = Path("manual_watchlist.json")
    if wl_path.exists():
        try:
            watchlist_names = [k for k in json.loads(wl_path.read_text(encoding="utf-8")).keys() if len(k) > 2]
        except Exception:
            pass
    wl_extra = []
    if watchlist_names:
        rot = int(time.time() // 3600) % len(watchlist_names)
        for offset in range(min(2, len(watchlist_names))):
            wl_extra.append(f'"{watchlist_names[(rot + offset) % len(watchlist_names)]}" intern')
    queries = (
        "Software Engineer Intern",
        "SDE Intern",
        "AI ML Intern",
        "Data Science Intern",
        "Backend Developer Intern",
    ) + tuple(wl_extra)
    rate_limited = False
    for kw in queries:
        if rate_limited:
            break
        for start in (0, 25):
            await asyncio.sleep(random.uniform(1.5, 3.0))
            u = (
                "https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search"
                f"?keywords={urllib.parse.quote_plus(kw)}&location=India&f_TPR={tpr}&f_E=1&start={start}"
            )
            try:
                r = await s.get(u, timeout=12)
                http_st = r.status_code
                if r.status_code in (429, 999) or "/authwall" in str(r.url):
                    rate_limited = True
                    break
                if r.status_code != 200:
                    break
                soup = BeautifulSoup(r.text, "html.parser")
                cards = soup.select("li")
                if not cards:
                    break
                for c in cards:
                    t_el = c.select_one("h3.base-search-card__title")
                    co_el = c.select_one("h4.base-search-card__subtitle")
                    loc_el = c.select_one("span.job-search-card__location")
                    a_el = c.select_one("a.base-card__full-link")
                    title = " ".join(t_el.get_text(" ", strip=True).split()) if t_el else ""
                    href = (a_el.get("href") or "").split("?")[0] if a_el else ""
                    if not title or not href or href in seen_u:
                        continue
                    seen_u.add(href)
                    raw_items.append({
                        "title": title,
                        "company": " ".join(co_el.get_text(" ", strip=True).split()) if co_el else "",
                        "location": " ".join(loc_el.get_text(" ", strip=True).split()) if loc_el else "India",
                        "url": href,
                        "stipend": "", "stipend_inr": None, "india_domiciled": True,
                    })
            except Exception:
                rate_limited = True
                break
    status_ovr = "rate_limited" if rate_limited and not raw_items else ("ok" if raw_items else ("rate_limited" if rate_limited else "waf_or_auth_walled"))
    return _filter_batch("linkedin_guest", raw_items, http_st, t0, filters, status_override=status_ovr, note=("circuit_breaker_triggered" if rate_limited else f"f_TPR={tpr}"))


async def probe_indeed_and_glassdoor(s: CurlAsyncSession, filters: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Probe Indeed & Glassdoor India guest HTML pages cleanly with fast Turnstile/403 bailout."""
    matches_all: List[Dict[str, Any]] = []
    traces: List[Dict[str, Any]] = []

    # Indeed India
    t0 = time.monotonic()
    ind_raw: List[Dict[str, Any]] = []
    ind_st = None
    ind_walled = False
    try:
        ri = await s.get("https://in.indeed.com/jobs?q=software+engineer+intern&l=India", timeout=12)
        ind_st = ri.status_code
        if ri.status_code in (403, 429) or any(k in ri.text.lower() for k in ("just a moment", "turnstile", "security check")):
            ind_walled = True
        elif ri.status_code == 200:
            si = BeautifulSoup(ri.text, "html.parser")
            for c in si.select(".job_seen_beacon"):
                t_el = c.select_one("h2.jobTitle, a.jcs-JobTitle span[title]")
                co_el = c.select_one("[data-testid='company-name'], .companyName")
                loc_el = c.select_one("[data-testid='text-location'], .companyLocation")
                a_el = c.select_one("a.jcs-JobTitle")
                title = " ".join(t_el.get_text(" ", strip=True).split()) if t_el else ""
                href = urllib.parse.urljoin("https://in.indeed.com", a_el.get("href", "")) if a_el and a_el.get("href") else ""
                if "890abcdef" in href:
                    continue
                if title and href:
                    ind_raw.append({
                        "title": title,
                        "company": " ".join(co_el.get_text(" ", strip=True).split()) if co_el else "",
                        "location": " ".join(loc_el.get_text(" ", strip=True).split()) if loc_el else "India",
                        "url": href, "stipend": "", "stipend_inr": None, "india_domiciled": True,
                    })
    except Exception:
        ind_walled = True
    m_i, tr_i = _filter_batch("indeed", ind_raw, ind_st, t0, filters, status_override="waf_or_auth_walled" if (ind_walled or not ind_raw) else "ok")
    matches_all.extend(m_i)
    traces.append(tr_i)

    # Glassdoor India
    t0 = time.monotonic()
    gd_raw: List[Dict[str, Any]] = []
    gd_st = None
    gd_walled = False
    try:
        rg = await s.get("https://www.glassdoor.co.in/Job/india-software-engineer-intern-jobs-SRCH_IL.0,5_IN115_KO6,30.htm", timeout=12)
        gd_st = rg.status_code
        if rg.status_code in (403, 429) or any(k in rg.text.lower() for k in ("just a moment", "help us protect", "turnstile")):
            gd_walled = True
        elif rg.status_code == 200:
            sg = BeautifulSoup(rg.text, "html.parser")
            for c in sg.select("li[data-test='jobListing'], div[class*='JobCard_jobCardContainer']"):
                t_el = c.select_one("[data-test='job-title'], a[class*='JobCard_jobTitle']")
                co_el = c.select_one("[class*='EmployerProfile_compactEmployerName'], [data-test='employer-short-name']")
                loc_el = c.select_one("[data-test='emp-location'], [class*='JobCard_location']")
                a_el = c.select_one("a[href*='job-listing']") or c.select_one("a[href]")
                title = " ".join(t_el.get_text(" ", strip=True).split()) if t_el else ""
                href = urllib.parse.urljoin("https://www.glassdoor.co.in", a_el.get("href", "")) if a_el and a_el.get("href") else ""
                if title and href:
                    gd_raw.append({
                        "title": title,
                        "company": " ".join(co_el.get_text(" ", strip=True).split()) if co_el else "",
                        "location": " ".join(loc_el.get_text(" ", strip=True).split()) if loc_el else "India",
                        "url": href, "stipend": "", "stipend_inr": None, "india_domiciled": True,
                    })
    except Exception:
        gd_walled = True
    m_g, tr_g = _filter_batch("glassdoor", gd_raw, gd_st, t0, filters, status_override="waf_or_auth_walled" if (gd_walled or not gd_raw) else "ok")
    matches_all.extend(m_g)
    traces.append(tr_g)

    return matches_all, [], traces


async def probe_walled_boards(s: CurlAsyncSession) -> List[Dict[str, Any]]:
    """Fast single-GET check on known WAF/auth-walled or NXDOMAIN boards (no Playwright)."""
    checks = [
        ("wellfound", "https://wellfound.com/jobs"),
        ("naukri", "https://www.naukri.com/jobapi/v3/search?noOfResults=1&keyword=software+intern"),
        ("internhire", "https://internhire.com/internships"),
    ]
    traces = []
    for src, u in checks:
        t0 = time.monotonic()
        st = None
        note = "waf_or_auth_walled"
        try:
            hdrs = {"appid": "109", "systemid": "Naukri"} if src == "naukri" else {}
            r = await s.get(u, headers=hdrs, timeout=8)
            st = r.status_code
            low = r.text.lower()
            if "turnstile" in low:
                note = "cloudflare_turnstile"
            elif "recaptcha" in low or st == 406:
                note = "recaptcha_406"
            elif st in (403, 429):
                note = f"http_{st}_blocked"
        except Exception as e:
            note = f"{type(e).__name__}"
        traces.append({
            "source": src, "status": "waf_or_auth_walled", "http_status": st,
            "raw_jobs": 0, "passed_role": 0, "passed_anti_spam": 0, "final_new_matches": 0,
            "elapsed_ms": int((time.monotonic() - t0) * 1000), "note": note,
        })
    return traces


def _filter_batch(
    source: str,
    raw_items: List[Dict[str, Any]],
    http_st: Optional[int],
    t0: float,
    filters: Dict[str, Any],
    status_override: Optional[str] = None,
    note: str = "",
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    wl_set = set()
    wl_path = Path("manual_watchlist.json")
    if wl_path.exists():
        try:
            wl_set = {normalize_company_norm(k) for k in json.loads(wl_path.read_text(encoding="utf-8")).keys()}
        except Exception:
            pass
    passed_role = 0
    passed_spam = 0
    out: List[Dict[str, Any]] = []
    seen_local = set()
    for item in raw_items:
        ok_rl, ok_sp, _ = is_clean_aggregator_job(
            item["title"],
            item["company"],
            item["location"],
            item["url"],
            item.get("stipend", ""),
            item.get("stipend_inr"),
            filters,
            india_domiciled=bool(item.get("india_domiciled")),
        )
        if ok_rl:
            passed_role += 1
        if ok_sp:
            pair = (normalize_company_norm(item["company"]), normalize_title_norm(item["title"]))
            if pair in seen_local:
                continue
            seen_local.add(pair)
            passed_spam += 1
            base_tag = SOURCE_TAGS.get(source, f"[{source}]")
            is_wl = normalize_company_norm(item["company"]) in wl_set
            out.append({
                "company": item["company"] or source,
                "ctc": item.get("stipend", ""),
                "title": item["title"],
                "url": item["url"],
                "location": item["location"],
                "source": source,
                "source_tag": f"{base_tag[:-1]} ★ Watchlist]" if is_wl and base_tag.endswith("]") else base_tag,
                "stipend_inr": item.get("stipend_inr"),
                "_wl": is_wl,
            })
    trace = {
        "source": source,
        "status": status_override or ("ok" if raw_items else "waf_or_auth_walled"),
        "http_status": http_st,
        "raw_jobs": len(raw_items),
        "passed_role": passed_role,
        "passed_anti_spam": passed_spam,
        "final_new_matches": len(out),
        "elapsed_ms": int((time.monotonic() - t0) * 1000),
        "note": note,
    }
    return out, trace


async def run_aggregators(filters: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Run all isolated public job boards & aggregators concurrently and write logs/aggregators_trace.jsonl."""
    AGGREGATORS_TRACE_FILE.parent.mkdir(parents=True, exist_ok=True)
    all_jobs: List[Dict[str, Any]] = []
    traces: List[Dict[str, Any]] = []
    async with CurlAsyncSession(impersonate="chrome", max_clients=20, timeout=15) as s:
        res_unstop, res_yc, res_vc, res_li, res_ig, res_waf = await asyncio.gather(
            probe_unstop(s, filters),
            probe_yc_jobs(s, filters),
            probe_vc_boards(s, filters),
            probe_linkedin_guest(s, filters),
            probe_indeed_and_glassdoor(s, filters),
            probe_walled_boards(s),
        )
        for jobs_list, tr in (res_unstop, res_yc, res_vc, res_li):
            all_jobs.extend(jobs_list)
            traces.append(tr)
        ig_jobs, _, ig_traces = res_ig
        all_jobs.extend(ig_jobs)
        traces.extend(ig_traces)
        traces.extend(res_waf)

    with AGGREGATORS_TRACE_FILE.open("w", encoding="utf-8") as fp:
        for tr in traces:
            fp.write(json.dumps(tr, ensure_ascii=False) + "\n")

    return all_jobs, traces
