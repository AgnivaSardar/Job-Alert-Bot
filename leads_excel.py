"""
Minimalistic Excel tracker (job_leads.xlsx) with lexicographical company blocks.
Preserves user-edited Status values across updates and inserts new leads into their company block.
"""

import datetime
import json
from pathlib import Path
from typing import Dict, List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

LEADS_XLSX_FILE = Path("job_leads.xlsx")
TAB_NAME = "Job Leads"
HEADERS = ["Company", "Role", "Location", "Apply link", "Pay", "Date applied", "Status", "Low CTC (LPA)", "High CTC (LPA)"]
MIN_CTC_LPA = 9.0
MIN_LOW_CTC_LPA = 8.0
EXCLUDED_COMPANIES = {"college kaksha"}
STATUS_OPTIONS = [
    "Lead", "Applied", "Under Review", "Shortlisted",
    "OA / Assessment", "Interviewing", "Offer",
    "On Hold", "Rejected", "Ghosted", "Closed", "Excluded", "Scam",
]
STATUS_COLORS = {
    "Lead":            ("DBEAFE", "1E40AF"),  # soft blue
    "Applied":         ("E0E7FF", "3730A3"),  # indigo
    "Under Review":    ("FEF3C7", "92400E"),  # amber
    "Shortlisted":     ("D1FAE5", "065F46"),  # mint green
    "OA / Assessment": ("FCE7F3", "9D174D"),  # pink
    "Interviewing":    ("FDE68A", "78350F"),  # gold
    "Offer":           ("86EFAC", "14532D"),  # bright green
    "On Hold":         ("FFEDD5", "9A3412"),  # orange
    "Rejected":        ("FEE2E2", "991B1B"),  # soft red
    "Ghosted":         ("F3F4F6", "4B5563"),  # gray
    "Closed":          ("E5E7EB", "374151"),  # dark gray
    "Excluded":        ("F3E8FF", "6B21A8"),  # purple
    "Scam":            ("FECACA", "7F1D1D"),  # dark red
}


def _normalize_status(val: str) -> str:
    s = (val or "").strip()
    low = s.lower()
    mapping = {
        "": "Lead", "new": "Lead", "lead": "Lead",
        "applied": "Applied",
        "under review": "Under Review", "under_review": "Under Review",
        "shortlisted": "Shortlisted",
        "oa": "OA / Assessment", "assessment": "OA / Assessment", "oa / assessment": "OA / Assessment",
        "interview": "Interviewing", "interviewing": "Interviewing",
        "offer": "Offer",
        "on hold": "On Hold", "on_hold": "On Hold", "hold": "On Hold",
        "rejected": "Rejected",
        "ghosted": "Ghosted",
        "closed": "Closed",
        "excluded": "Excluded",
        "scam": "Scam",
    }
    return mapping.get(low, s if s in STATUS_OPTIONS else "Lead")


def _load_company_ctc_map() -> Dict[str, tuple]:
    """Load Low/High CTC (LPA) map from companies.xlsx ('All Companies' tab)."""
    ctc_map: Dict[str, tuple] = {}
    xlsx = Path("companies.xlsx")
    if not xlsx.exists():
        return ctc_map
    try:
        wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
        ws = wb["All Companies"] if "All Companies" in wb.sheetnames else wb.active
        rows = ws.iter_rows(values_only=True)
        hdrs = [str(h or "").strip().lower() for h in next(rows, [])]
        ci_co = next((i for i, h in enumerate(hdrs) if "company" in h), 0)
        ci_lo = next((i for i, h in enumerate(hdrs) if "low" in h and "ctc" in h), None)
        ci_hi = next((i for i, h in enumerate(hdrs) if "high" in h and "ctc" in h), None)
        for r in rows:
            co = str(r[ci_co] or "").strip() if ci_co < len(r) else ""
            if not co:
                continue
            lo = str(r[ci_lo] or "").strip() if ci_lo is not None and ci_lo < len(r) else ""
            hi = str(r[ci_hi] or "").strip() if ci_hi is not None and ci_hi < len(r) else ""
            if lo or hi:
                ctc_map[co.lower()] = (lo, hi)
        wb.close()
    except Exception:
        pass
    return ctc_map


def _parse_lpa_range(ctc_str: str):
    """Extract (low_lpa, high_lpa) from strings like '25-45 LPA' or '8.0-15.8 LPA'."""
    import re
    s = (ctc_str or "").strip()
    if not s or "month" in s.lower() or "inr" in s.lower() or "₹" in s:
        return "", ""
    nums = re.findall(r"\d+(?:\.\d+)?", s)
    if len(nums) >= 2:
        return nums[0], nums[1]
    if len(nums) == 1:
        return nums[0], nums[0]
    return "", ""


def _to_int_ctc(val: str) -> str:
    """Convert numeric CTC string to a 2-digit zero-padded integer string (e.g. '6' -> '06', '9.5' -> '10')."""
    s = (val or "").strip().rstrip(".")
    if not s:
        return ""
    try:
        return f"{int(round(float(s))):02d}"
    except ValueError:
        return ""


_GEMINI_CACHE_FILE = Path("gemini_ctc_cache.json")
_GEMINI_CACHE: Dict[str, tuple] = {}


def _load_gemini_cache() -> None:
    if not _GEMINI_CACHE and _GEMINI_CACHE_FILE.exists():
        try:
            data = json.loads(_GEMINI_CACHE_FILE.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                for k, v in data.items():
                    if isinstance(v, list) and len(v) == 2:
                        _GEMINI_CACHE[k] = (str(v[0]), str(v[1]))
        except Exception:
            pass


def _save_gemini_cache() -> None:
    try:
        _GEMINI_CACHE_FILE.write_text(
            json.dumps({k: list(v) for k, v in sorted(_GEMINI_CACHE.items())}, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def _estimate_ctc_with_gemini(company: str, title: str) -> tuple:
    """Query Gemini API for entry-level SDE/tech PPO CTC (low, high) in LPA."""
    import os, re, urllib.request
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key or not company:
        return "", ""
    _load_gemini_cache()
    ck = f"{company.strip().lower()}|{title.strip().lower()[:60]}"
    if ck in _GEMINI_CACHE:
        return _GEMINI_CACHE[ck]
    prompt = (
        f"Estimate the typical entry-level SDE/tech full-time PPO total CTC range in India (in LPA, integers only) "
        f"for company '{company}' and role '{title}'. Be conservative and realistic: only give >=8 LPA if '{company}' "
        f"is a known established product company, MNC, or well-funded tech firm in India; for small/unlisted/unknown "
        f"Indian startups, agencies, or training/edtech firms, estimate realistically (typically 3-6 or 4-7 LPA). "
        f"Reply ONLY in format: LOW-HIGH (e.g. 4-7)."
    )
    body = json.dumps({
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"maxOutputTokens": 20, "temperature": 0},
    }).encode("utf-8")
    for model in ("gemini-3-flash-preview", "gemini-3.1-flash-lite", "gemini-3.1-flash-lite-preview"):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
        try:
            req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json"}, method="POST")
            with urllib.request.urlopen(req, timeout=12) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            txt = data["candidates"][0]["content"]["parts"][0]["text"].strip()
            nums = re.findall(r"\d+(?:\.\d+)?", txt)
            if len(nums) >= 2:
                res = (_to_int_ctc(nums[0]), _to_int_ctc(nums[1]))
                _GEMINI_CACHE[ck] = res
                _save_gemini_cache()
                return res
            if len(nums) == 1:
                v = _to_int_ctc(nums[0])
                res = (v, v)
                _GEMINI_CACHE[ck] = res
                _save_gemini_cache()
                return res
        except Exception:
            continue
    return "", ""


def filter_qualified_jobs(jobs: List[Dict[str, str]]) -> List[Dict[str, str]]:
    """Filter candidate jobs by EXCLUDED_COMPANIES and >=8 LPA Low / >=9 LPA High CTC before alerting."""
    ctc_map = _load_company_ctc_map()
    kept: List[Dict[str, str]] = []
    for m in jobs:
        comp = str(m.get("company") or "").strip()
        title = str(m.get("title") or "").strip()
        if not comp or not title or comp.lower() in EXCLUDED_COMPANIES:
            continue
        ctc_raw = str(m.get("ctc") or "").strip()
        low_v, high_v = _parse_lpa_range(ctc_raw)
        if (not low_v and not high_v) and comp.lower() in ctc_map:
            low_v, high_v = ctc_map[comp.lower()]
        if not low_v or not high_v:
            g_lo, g_hi = _estimate_ctc_with_gemini(comp, title)
            low_v = low_v or g_lo
            high_v = high_v or g_hi
        if not _passes_min_ctc(low_v, high_v):
            continue
        m_copy = dict(m)
        if low_v and high_v and not m_copy.get("ctc"):
            m_copy["ctc"] = f"{low_v}-{high_v} LPA"
        kept.append(m_copy)
    return kept


def _passes_min_ctc(low_s: str, high_s: str) -> bool:
    """Require known/estimated Low CTC >= 8 LPA (and High CTC >= 9 LPA) for new Leads."""
    if not low_s and not high_s:
        return False
    try:
        if low_s:
            if float(low_s) < MIN_LOW_CTC_LPA:
                return False
        else:
            return False
        if high_s and float(high_s) < MIN_CTC_LPA:
            return False
    except ValueError:
        return False
    return True


def _clean_url_for_dedup(url: str) -> str:
    import re
    from urllib.parse import urlparse, parse_qs, urlencode, urlunparse
    u = (url or "").strip().rstrip("/")
    if not u:
        return ""
    p = urlparse(u)
    host = p.netloc.lower()
    path = re.sub(r"/en-us/", "/", p.path, flags=re.I)
    if "indeed.com" in host and "jk=" in p.query:
        qs = parse_qs(p.query)
        q = urlencode({"jk": qs["jk"][0]}) if "jk" in qs else ""
        return urlunparse((p.scheme.lower(), host, path, "", q, ""))
    if "workable.com" in host:
        m = re.search(r"/j/([A-Za-z0-9]+)", path)
        if m:
            return f"https://apply.workable.com/j/{m.group(1)}"
    qs = {k: v for k, v in parse_qs(p.query).items() if k.lower() not in ("gh_jid", "utm_source", "utm_medium", "utm_campaign", "bb")}
    q = urlencode(qs, doseq=True) if qs else ""
    return urlunparse((p.scheme.lower(), host, path.rstrip("/"), "", q, "")).lower()


_DEDUP_COMPANY_ALIASES = {
    "target corporation": "target",
    "target in india": "target",
    "normalyze": "proofpoint",
}


def _dedup_company_key(company: str) -> str:
    c = (company or "").strip().lower()
    return _DEDUP_COMPANY_ALIASES.get(c, c)


def _norm_title_for_dedup(title: str) -> str:
    import re
    t = (title or "").strip()
    # Cut off trailing description blocks introduced by ', req ', '; ', or prose sentences
    t = re.split(
        r"\s*(?:\([^)]*(?:;|req\b|job\s+\d|lever\b|greenhouse\b|workday\b|keka\b|linkedin\b|posting\b|eligibility\b|employer\b)|\.\s+(?:posting|no\s+|the\s+|eligibility|applied|rejected|closed|withdrawn|excluded|work\s+is|this\s+is|note:)|,\s*req\s+)",
        t,
        maxsplit=1,
        flags=re.I,
    )[0].strip()
    t = t.lower()
    # Keep role words from leading bracket tags like [Backend, Onsite], drop mode words
    t = re.sub(r"[\[\]]", " ", t)
    t = re.sub(r"\b(?:onsite|remote|hybrid)\b", "", t)
    # Strip parentheticals >= 18 chars or containing req/job/id
    t = re.sub(r"\s*\([^)]{18,}\)", "", t)
    t = re.sub(r"\s*\((?:\d+|r\d+|jr\d+|wd\d+|req\s*\w+|job\s+\w+|linkedin\s+\w+|greenhouse\s*\w*|workday\s*\w*|lever\s*\w*|keka\s+\w+|2 positions|3 positions|sey\w+|cmv\w+)[^)]*\)", "", t, flags=re.I)
    t = re.sub(r"\s*\([^)]*$", "", t)
    t = re.sub(r"\.?\s*\b(?:applied|rejected|closed|withdrawn|excluded|ghosted|note|shortlisted)\b.*$", "", t, flags=re.I)
    t = re.sub(r"\b(?:req|r\d{5,}|jr\d{5,}|wd\d{5,})\b", "", t, flags=re.I)
    t = re.sub(r"\btech\b", "technology", t)
    t = re.sub(r"\bdev\b", "development", t)
    t = re.sub(r"\bengg\b", "engineering", t)
    tokens = [w for w in re.findall(r"[a-z0-9]+", t) if w not in ("and", "of", "for", "the", "in", "at", "2027")]
    return " ".join(sorted(tokens))


def _extract_job_id(title: str, url: str) -> str:
    """Extract a canonical requisition/job ID from title or URL if present."""
    import re
    for s in (title or "", url or ""):
        # Workday / Oracle / Greenhouse / LinkedIn / Amazon / Lever-like IDs
        m = re.search(r"(?:_|-|/|\b)(JR\d{5,}|REQ\d{5,}|R-?\d{5,}|REF\d{5,}[A-Z]?|26\d{6,}|\d{6,})(?:\b|/|$|\?)", s, re.I)
        if m:
            return m.group(1).upper().lstrip("_-/")
    return ""


def _canon_key(title: str, url: str) -> str:
    return f"{_norm_title_for_dedup(title)}|{_clean_url_for_dedup(url)}"


def update_leads_excel(matches: List[Dict[str, str]], xlsx_path: Path = LEADS_XLSX_FILE) -> int:
    """
    Create or update job_leads.xlsx from matched job dicts.
    Preserves existing Status values by canonical URL; groups by company lexicographically.
    Returns total rows written.
    """
    existing_status: Dict[str, str] = {}
    existing_dates: Dict[str, str] = {}
    existing_rows: List[Dict[str, str]] = []
    today_str = datetime.date.today().isoformat()
    ctc_map = _load_company_ctc_map()

    if xlsx_path.exists():
        wb_old = openpyxl.load_workbook(xlsx_path, data_only=True)
        ws_old = wb_old[TAB_NAME] if TAB_NAME in wb_old.sheetnames else wb_old.active
        hdrs = [str(c.value or "").strip() for c in ws_old[1]]
        col_idx = {h: i for i, h in enumerate(hdrs)}
        last_company = ""
        for row in ws_old.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            url_val = str(row[col_idx.get("Apply link", col_idx.get("URL", 3))] or "").strip()
            st_val = _normalize_status(str(row[col_idx.get("Status", 6)] or "Lead"))
            dt_val = str(row[col_idx.get("Date applied", col_idx.get("Date Added", 5))] or today_str).strip()
            comp_val = str(row[col_idx.get("Company", 0)] or "").strip()
            if comp_val:
                last_company = comp_val
            else:
                comp_val = last_company
            title_val = str(row[col_idx.get("Role", col_idx.get("Title", 1))] or "").strip()
            loc_val = str(row[col_idx.get("Location", 2)] or "").strip()
            pay_val = str(row[col_idx.get("Pay", col_idx.get("CTC / Stipend", 4))] or "").strip() or "Not specified"
            low_val = str(row[col_idx["Low CTC (LPA)"]] or "").strip() if "Low CTC (LPA)" in col_idx else ""
            high_val = str(row[col_idx["High CTC (LPA)"]] or "").strip() if "High CTC (LPA)" in col_idx else ""
            if not low_val and not high_val:
                low_val, high_val = _parse_lpa_range(pay_val)
            if (not low_val and not high_val) and comp_val.lower() in ctc_map:
                low_val, high_val = ctc_map[comp_val.lower()]
            is_tracked = (st_val != "Lead")
            if title_val and (is_tracked or _passes_min_ctc(low_val, high_val)):
                ck = _canon_key(title_val, url_val or "not-saved")
                existing_status[ck] = st_val or "Lead"
                existing_dates[ck] = dt_val or today_str
                existing_rows.append({
                    "company": comp_val,
                    "title": title_val,
                    "location": loc_val,
                    "url": url_val or "Not saved",
                    "pay": pay_val,
                    "date_added": dt_val or today_str,
                    "status": st_val or "Lead",
                    "low_ctc": _to_int_ctc(low_val),
                    "high_ctc": _to_int_ctc(high_val),
                })
        wb_old.close()

    merged: Dict[str, Dict[str, str]] = {}
    for r in existing_rows:
        merged[_canon_key(r["title"], r["url"])] = r

    for m in matches:
        u = str(m.get("url") or "").strip()
        t = str(m.get("title") or "").strip()
        comp_str = str(m.get("company") or "").strip()
        if not t or not u or comp_str.lower() in EXCLUDED_COMPANIES:
            continue
        ck = _canon_key(t, u)
        if ck in merged:
            continue
        ctc_raw = str(m.get("ctc") or "").strip()
        low_v, high_v = _parse_lpa_range(ctc_raw)
        if (not low_v and not high_v) and comp_str.lower() in ctc_map:
            low_v, high_v = ctc_map[comp_str.lower()]
        if not low_v or not high_v:
            g_lo, g_hi = _estimate_ctc_with_gemini(comp_str, t)
            low_v = low_v or g_lo
            high_v = high_v or g_hi
        if not _passes_min_ctc(low_v, high_v):
            continue
        merged[ck] = {
            "company": comp_str,
            "title": t,
            "location": str(m.get("location") or "").strip(),
            "url": u,
            "pay": ctc_raw or "Not specified",
            "date_added": existing_dates.get(ck, today_str),
            "status": existing_status.get(ck, "Lead"),
            "low_ctc": _to_int_ctc(low_v),
            "high_ctc": _to_int_ctc(high_v),
        }

    # Deduplicate same company + normalized title:
    # keep distinct job IDs on the same ATS separate, while merging Lead rows that
    # match a tracked (non-Lead) row across providers (e.g. LinkedIn vs Workday).
    from urllib.parse import urlparse
    by_co_title: Dict[tuple, List[Dict[str, str]]] = {}
    for r in merged.values():
        if r["company"].lower() in EXCLUDED_COMPANIES:
            continue
        tk = (_dedup_company_key(r["company"]), _norm_title_for_dedup(r["title"]))
        by_co_title.setdefault(tk, []).append(r)

    deduped_list: List[Dict[str, str]] = []
    for tk, grp in by_co_title.items():
        by_jid: Dict[str, Dict[str, str]] = {}
        no_jid: List[Dict[str, str]] = []
        for r in grp:
            jid = _extract_job_id(r["title"], r["url"])
            if jid:
                prev = by_jid.get(jid)
                if prev is None:
                    by_jid[jid] = r
                else:
                    p_sc = (prev["status"] != "Lead", prev["url"].startswith("http"), bool(prev["date_added"]), len(prev["title"]))
                    c_sc = (r["status"] != "Lead", r["url"].startswith("http"), bool(r["date_added"]), len(r["title"]))
                    if c_sc > p_sc:
                        if prev["status"] != "Lead" and r["status"] == "Lead":
                            r["status"] = prev["status"]
                        by_jid[jid] = r
            else:
                no_jid.append(r)
        if by_jid:
            # Merge no_jid rows into the best matching by_jid row (carrying over non-Lead status)
            best_jid_key = max(by_jid.keys(), key=lambda k: (by_jid[k]["status"] != "Lead", by_jid[k]["url"].startswith("http"), len(by_jid[k]["title"])))
            target = by_jid[best_jid_key]
            for nr in no_jid:
                if target["status"] == "Lead" and nr["status"] != "Lead":
                    target["status"] = nr["status"]
                if not target["date_added"] and nr["date_added"]:
                    target["date_added"] = nr["date_added"]
                if not target["url"].startswith("http") and nr["url"].startswith("http"):
                    target["url"] = nr["url"]
            has_tracked = any(v["status"] != "Lead" for v in by_jid.values())
            for v in by_jid.values():
                if has_tracked and v["status"] == "Lead":
                    continue
                deduped_list.append(v)
        else:
            best = max(no_jid, key=lambda r: (r["status"] != "Lead", r["url"].startswith("http"), bool(r["date_added"]), len(r["title"])))
            deduped_list.append(best)

    # Sort lexicographically by company (case-insensitive), then title
    ordered = sorted(deduped_list, key=lambda r: (r["company"].lower(), r["title"].lower(), r["url"].lower()))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = TAB_NAME
    ws.views.sheetView[0].showGridLines = True

    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws.append(HEADERS)
    for col_i in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=1, column=col_i)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    fill_a = PatternFill("solid", fgColor="FFFFFF")
    fill_b = PatternFill("solid", fgColor="F8FAFC")
    COMPANY_PALETTE = ["DBEAFE", "D1FAE5", "FEF3C7", "FCE7F3", "E0E7FF", "EDE9FE"]
    link_font = Font(name="Calibri", size=10, color="2563EB", underline="single")
    body_font = Font(name="Calibri", size=10, color="111827")
    company_font = Font(name="Calibri", size=10, bold=False, color="111827")
    thin_side = Side(style="thin", color="E5E7EB")
    block_top_side = Side(style="thin", color="CBD5E1")

    prev_comp = None
    block_toggle = False
    block_idx = -1
    company_blocks = []  # (start_row, end_row, palette_hex)
    for r_idx, item in enumerate(ordered, start=2):
        comp_low = item["company"].lower()
        is_new_block = comp_low != prev_comp
        if is_new_block:
            block_toggle = not block_toggle
            block_idx += 1
            prev_comp = comp_low
            company_blocks.append([r_idx, r_idx, COMPANY_PALETTE[block_idx % len(COMPANY_PALETTE)]])
        else:
            company_blocks[-1][1] = r_idx
        row_fill = fill_a if block_toggle else fill_b
        comp_fill = PatternFill("solid", fgColor=company_blocks[-1][2])
        top_side = block_top_side if is_new_block else thin_side
        row_border = Border(top=top_side, bottom=thin_side, left=thin_side, right=thin_side)

        vals = [
            item["company"], item["title"], item["location"], item["url"],
            item.get("pay", "Not published"), item.get("date_added", today_str),
            item["status"], item.get("low_ctc", ""), item.get("high_ctc", ""),
        ]
        ws.append(vals)
        for c_idx in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill = comp_fill if c_idx == 1 else row_fill
            cell.border = row_border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if c_idx == 1:
                cell.font = company_font
            elif c_idx == 4 and item["url"].startswith("http"):
                cell.hyperlink = item["url"]
                cell.font = link_font
            elif c_idx == 7:
                bg, fg = STATUS_COLORS.get(item["status"], ("F3F4F6", "111827"))
                cell.fill = PatternFill("solid", fgColor=bg)
                cell.font = Font(name="Calibri", size=10, bold=True, color=fg)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = body_font
        ws.row_dimensions[r_idx].height = 24

    # Minimalistic Status dropdown on column G
    dv = DataValidation(type="list", formula1='"' + ",".join(STATUS_OPTIONS) + '"', allow_blank=False)
    ws.add_data_validation(dv)
    if ordered:
        dv.add(f"G2:G{len(ordered) + 1}")
        ws.auto_filter.ref = f"A1:I{len(ordered) + 1}"

    for start_r, end_r, _ in company_blocks:
        if end_r > start_r:
            ws.merge_cells(start_row=start_r, start_column=1, end_row=end_r, end_column=1)

    widths = [28, 42, 26, 36, 22, 14, 16, 14, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(xlsx_path)
    sync_to_gsheet(ordered)
    return len(ordered)


GSHEET_ID = "1XuXDpO1O-ehkwO8f84_12HaBEs57UQjIA_hwPw6fWag"


def sync_to_gsheet(ordered: List[Dict[str, str]], sheet_id: str = GSHEET_ID) -> None:
    """Sync ordered leads to Google Sheets if GOOGLE_SERVICE_ACCOUNT_JSON is configured."""
    import os
    sa_raw = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    sa_file = Path("google_service_account.json")
    if not sa_raw and not sa_file.exists():
        print("[INFO] Google Sheet sync skipped (set GOOGLE_SERVICE_ACCOUNT_JSON secret to enable).")
        return
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError:
        print("[INFO] Google Sheet sync skipped (install gspread & google-auth to enable).")
        return
    try:
        creds_info = json.loads(sa_raw) if sa_raw else json.loads(sa_file.read_text(encoding="utf-8"))
        creds = Credentials.from_service_account_info(creds_info, scopes=["https://www.googleapis.com/auth/spreadsheets"])
        gc = gspread.authorize(creds)
        sh = gc.open_by_key(sheet_id)
        try:
            ws = sh.worksheet(TAB_NAME)
        except gspread.WorksheetNotFound:
            ws = sh.add_worksheet(title=TAB_NAME, rows=max(200, len(ordered) + 20), cols=len(HEADERS))
        existing_rows = ws.get_all_values()
        gs_status: Dict[str, str] = {}
        gs_dates: Dict[str, str] = {}
        today_str = datetime.date.today().isoformat()
        if len(existing_rows) > 1:
            hdrs = existing_rows[0]
            ci = {h: i for i, h in enumerate(hdrs)}
            if "Apply link" in ci or "URL" in ci:
                u_col = ci.get("Apply link", ci.get("URL"))
                t_col = ci.get("Role", ci.get("Title"))
                d_col = ci.get("Date applied", ci.get("Date Added"))
                s_col = ci.get("Status")
                for r in existing_rows[1:]:
                    t_v = r[t_col] if t_col is not None and t_col < len(r) else ""
                    u_v = r[u_col] if u_col is not None and u_col < len(r) else ""
                    s_v = _normalize_status(r[s_col] if s_col is not None and s_col < len(r) else "Lead")
                    d_v = r[d_col] if d_col is not None and d_col < len(r) else today_str
                    if u_v:
                        ck = _canon_key(t_v, u_v)
                        gs_status[ck] = s_v or "Lead"
                        gs_dates[ck] = d_v or today_str
        values = [HEADERS]
        for item in ordered:
            ck = _canon_key(item["title"], item["url"])
            gs_st = gs_status.get(ck, "Lead")
            st = gs_st if gs_st != "Lead" else item["status"]
            dt = gs_dates.get(ck, item.get("date_added", today_str))
            values.append([
                item["company"], item["title"], item["location"], item["url"],
                item.get("pay", "Not specified") or "Not specified", dt, st,
                item.get("low_ctc", ""), item.get("high_ctc", ""),
            ])
        new_rows = max(len(ordered) + 10, len(existing_rows) + 5, 100)
        ws.resize(rows=new_rows, cols=len(HEADERS))
        sh.batch_update({
            "requests": [{
                "unmergeCells": {
                    "range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": new_rows, "startColumnIndex": 0, "endColumnIndex": len(HEADERS)}
                }
            }]
        })
        ws.clear()
        ws.update(range_name="A1", values=values, value_input_option="RAW")
        if ordered:
            def _hex_to_rgb(hx: str):
                return {"red": int(hx[0:2], 16) / 255.0, "green": int(hx[2:4], 16) / 255.0, "blue": int(hx[4:6], 16) / 255.0}

            reqs = [
                {
                    "repeatCell": {
                        "range": {"sheetId": ws.id, "startRowIndex": 1, "endRowIndex": new_rows, "startColumnIndex": 0, "endColumnIndex": 1},
                        "cell": {"userEnteredFormat": {"backgroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}, "textFormat": {"bold": False, "fontSize": 10}}},
                        "fields": "userEnteredFormat(backgroundColor,textFormat)",
                    }
                },
                {
                    "repeatCell": {
                        "range": {"sheetId": ws.id, "startRowIndex": 1, "endRowIndex": len(ordered) + 1, "startColumnIndex": 7, "endColumnIndex": 9},
                        "cell": {"userEnteredFormat": {"numberFormat": {"type": "TEXT"}}},
                        "fields": "userEnteredFormat.numberFormat",
                    }
                },
                {
                    "setDataValidation": {
                        "range": {"sheetId": ws.id, "startRowIndex": 1, "endRowIndex": len(ordered) + 1, "startColumnIndex": 6, "endColumnIndex": 7},
                        "rule": {
                            "condition": {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": s} for s in STATUS_OPTIONS]},
                            "showCustomUi": True,
                            "strict": True,
                        },
                    }
                },
                {
                    "setBasicFilter": {
                        "filter": {"range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": len(ordered) + 1, "startColumnIndex": 0, "endColumnIndex": 9}}
                    }
                },
            ]
            for st_name, (bg_hex, fg_hex) in STATUS_COLORS.items():
                reqs.append({
                    "addConditionalFormatRule": {
                        "rule": {
                            "ranges": [{"sheetId": ws.id, "startRowIndex": 1, "endRowIndex": len(ordered) + 1, "startColumnIndex": 6, "endColumnIndex": 7}],
                            "booleanRule": {
                                "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": st_name}]},
                                "format": {
                                    "backgroundColor": _hex_to_rgb(bg_hex),
                                    "textFormat": {"foregroundColor": _hex_to_rgb(fg_hex), "bold": True},
                                },
                            },
                        },
                        "index": 0,
                    }
                })
            # Merge and color-code Company blocks in Column A
            gs_palette = ["DBEAFE", "D1FAE5", "FEF3C7", "FCE7F3", "E0E7FF", "EDE9FE"]
            g_blocks = []
            prev_c = None
            for idx_o, it_o in enumerate(ordered, start=1):
                c_low = it_o["company"].lower()
                if c_low != prev_c:
                    prev_c = c_low
                    g_blocks.append([idx_o, idx_o + 1, gs_palette[len(g_blocks) % len(gs_palette)]])
                else:
                    g_blocks[-1][1] = idx_o + 1
            for s_r, e_r, bg_hx in g_blocks:
                if e_r - s_r > 1:
                    reqs.append({
                        "mergeCells": {
                            "range": {"sheetId": ws.id, "startRowIndex": s_r, "endRowIndex": e_r, "startColumnIndex": 0, "endColumnIndex": 1},
                            "mergeType": "MERGE_ALL",
                        }
                    })
                reqs.append({
                    "repeatCell": {
                        "range": {"sheetId": ws.id, "startRowIndex": s_r, "endRowIndex": e_r, "startColumnIndex": 0, "endColumnIndex": 1},
                        "cell": {
                            "userEnteredFormat": {
                                "backgroundColor": _hex_to_rgb(bg_hx),
                                "verticalAlignment": "MIDDLE",
                                "textFormat": {"bold": False, "fontSize": 10},
                            }
                        },
                        "fields": "userEnteredFormat(backgroundColor,verticalAlignment,textFormat)",
                    }
                })
            sh.batch_update({"requests": reqs})
        print(f"[INFO] Synced {len(ordered)} leads to Google Sheet ({sheet_id}).")
    except Exception as exc:
        print(f"[WARN] Google Sheet sync failed: {type(exc).__name__}: {exc!r}")


if __name__ == "__main__":
    latest = Path("reports/latest_matches.json")
    data = json.loads(latest.read_text(encoding="utf-8")) if latest.exists() else []
    cnt = update_leads_excel(data)
    print(f"[PASS] Wrote {cnt} rows to {LEADS_XLSX_FILE} (tab: '{TAB_NAME}')")
