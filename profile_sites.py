"""
Layer 0 — Full-sheet profiler & auto-discovery cache.
Reads ALL companies from companies.xlsx ('All Companies' tab), follows redirects,
inspects HTML for embedded ATS domains, and saves ats_cache.json.
"""

import asyncio
import json
import re
import sys
import urllib.parse
from collections import Counter
from pathlib import Path
from typing import Dict, Optional, Tuple

import aiohttp
import openpyxl
from bs4 import BeautifulSoup
from curl_cffi.requests import AsyncSession as CurlAsyncSession

LOCAL_XLSX_FILE = Path("companies.xlsx")
ATS_CACHE_FILE = Path("ats_cache.json")
SHEET_TAB_NAME = "All Companies"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}

ATS_URL_RULES = [
    ("greenhouse", re.compile(r"https?://(?:job-boards|boards)(?:\.eu)?\.greenhouse\.io/[^\s\"'<>]+", re.I)),
    ("lever", re.compile(r"https?://jobs\.(?:eu\.)?lever\.co/[^\s\"'<>]+", re.I)),
    ("ashby", re.compile(r"https?://jobs\.ashbyhq\.com/[^\s\"'<>]+", re.I)),
    ("workday", re.compile(r"https?://[^/]+\.myworkdayjobs\.com[^\s\"'<>]*", re.I)),
    ("smartrecruiters", re.compile(r"https?://careers\.smartrecruiters\.com/[^\s\"'<>]+", re.I)),
    ("amazon", re.compile(r"https?://(?:www\.)?amazon\.jobs[^\s\"'<>]*", re.I)),
    ("oraclecloud", re.compile(r"https?://[^/]+(?:\.oraclecloud\.com|/hcmUI/CandidateExperience)[^\s\"'<>]*", re.I)),
    ("eightfold", re.compile(r"https?://[^/]+\.eightfold\.ai[^\s\"'<>]*", re.I)),
    ("keka", re.compile(r"https?://[^/]+\.keka\.com/careers[^\s\"'<>]*", re.I)),
    ("zohorecruit", re.compile(r"https?://[^/]+\.zohorecruit\.(?:in|com|eu|com\.au|jp)[^\s\"'<>]*", re.I)),
    ("workable", re.compile(r"https?://apply\.workable\.com/[^\s\"'<>]+", re.I)),
    ("rippling", re.compile(r"https?://ats\.rippling\.com/[^\s\"'<>]+", re.I)),
    ("gem", re.compile(r"https?://jobs\.gem\.com/[^\s\"'<>]+", re.I)),
    ("bamboohr", re.compile(r"https?://[^/]+\.bamboohr\.com/careers[^\s\"'<>]*", re.I)),
    ("breezy", re.compile(r"https?://[^/]+\.breezy\.hr[^\s\"'<>]*", re.I)),
    ("pinpoint", re.compile(r"https?://[^/]+\.pinpointhq\.com[^\s\"'<>]*", re.I)),
    ("recruitee", re.compile(r"https?://[^/]+\.recruitee\.com[^\s\"'<>]*", re.I)),
    ("personio", re.compile(r"https?://[^/]+\.jobs\.personio\.de[^\s\"'<>]*", re.I)),
    ("teamtailor", re.compile(r"https?://[^/]+\.teamtailor\.com[^\s\"'<>]*", re.I)),
    ("freshteam", re.compile(r"https?://[^/]+\.freshteam\.com/jobs[^\s\"'<>]*", re.I)),
]

ASSET_NOISE_RE = re.compile(r"(?:ce-custom\.js|/CandExpStatic/|/my-profile/sign-in|embedjobs/js/)", re.I)


def detect_ats_from_url(url: str) -> Tuple[str, str]:
    """Return (ats_type, matched_url) if URL matches a known ATS."""
    for ats_name, pattern in ATS_URL_RULES:
        if m := pattern.search(url):
            matched = m.group(0)
            if ASSET_NOISE_RE.search(matched):
                continue
            return ats_name, matched
    return "unknown", url


def detect_ats_in_html(html_text: str, page_url: str) -> Tuple[str, Optional[str]]:
    """Inspect <script>, <iframe>, <a> tags and Eightfold markers for embedded ATS."""
    if any(m in html_text for m in ("pcsx-theme-", "EFSmartApplyCustom", "Page Not Found | Eightfold")):
        return "eightfold", page_url
    soup = BeautifulSoup(html_text, "html.parser")
    candidates = []
    for tag in soup.find_all(["iframe", "script", "a"]):
        for attr in ("src", "href"):
            val = tag.get(attr)
            if val and isinstance(val, str):
                candidates.append(val)
    blob = "\n".join(candidates)
    for ats_name, pattern in ATS_URL_RULES:
        if m := pattern.search(blob):
            matched = m.group(0)
            if ASSET_NOISE_RE.search(matched):
                if ats_name == "keka":
                    return "keka", page_url
                continue
            return ats_name, matched
    return "unknown", None


async def profile_one(
    sem: asyncio.Semaphore,
    session: aiohttp.ClientSession,
    curl_session: CurlAsyncSession,
    company: str,
    url: str,
) -> Tuple[str, Dict[str, str]]:
    """Profile a single company URL and return its ATS cache entry."""
    ats, target = detect_ats_from_url(url)
    if ats != "unknown":
        return company, {"ats": ats, "target_url": target, "original_url": url, "final_url": url}

    async with sem:
        final_url = url
        html_text = ""
        need_curl = False
        try:
            async with session.get(
                url, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15), ssl=False
            ) as resp:
                final_url = str(resp.url)
                if resp.status == 403:
                    need_curl = True
                elif resp.status == 200 and "html" in resp.headers.get("Content-Type", "").lower():
                    html_text = await resp.text(errors="ignore")
        except Exception:
            need_curl = True

        if need_curl:
            try:
                c_resp = await curl_session.get(url, timeout=15, allow_redirects=True)
                final_url = str(c_resp.url)
                if c_resp.status_code == 200:
                    html_text = c_resp.text
            except Exception:
                pass

        ats, target = detect_ats_from_url(final_url)
        if ats == "unknown" and html_text:
            ats, emb_url = detect_ats_in_html(html_text, final_url)
            if emb_url:
                target = emb_url

        return company, {
            "ats": ats,
            "target_url": target or final_url,
            "original_url": url,
            "final_url": final_url,
        }


async def main() -> None:
    wb = openpyxl.load_workbook(LOCAL_XLSX_FILE, data_only=True)
    ws = wb[SHEET_TAB_NAME]
    headers = [c.value for c in ws[1]]
    comp_idx = headers.index("Company") + 1
    url_idx = headers.index("Job search page") + 1

    companies = []
    for row in range(2, ws.max_row + 1):
        comp = ws.cell(row=row, column=comp_idx).value
        cell = ws.cell(row=row, column=url_idx)
        url = cell.hyperlink.target if cell.hyperlink else None
        if comp and url and url.startswith(("http://", "https://")):
            companies.append((str(comp).strip(), url.strip()))

    print(f"[INFO] Profiling {len(companies)} companies...")
    sem = asyncio.Semaphore(20)
    connector = aiohttp.TCPConnector(limit=30)
    async with aiohttp.ClientSession(
        connector=connector, max_line_size=65536, max_field_size=65536
    ) as session, CurlAsyncSession(impersonate="chrome") as curl_session:
        tasks = [profile_one(sem, session, curl_session, c, u) for c, u in companies]
        results = await asyncio.gather(*tasks)

    cache = dict(results)
    ATS_CACHE_FILE.write_text(json.dumps(cache, indent=2), encoding="utf-8")
    counts = Counter(v["ats"] for v in cache.values())
    print(f"[INFO] Saved {len(cache)} entries to {ATS_CACHE_FILE}")
    print("[INFO] ATS breakdown:", dict(counts.most_common()))


if __name__ == "__main__":
    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsSelectorEventLoopPolicy())
    asyncio.run(main())
