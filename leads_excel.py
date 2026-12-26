"""
Minimalistic Excel tracker (job_leads.xlsx) with lexicographical company blocks.
Preserves user-edited Status values across updates and inserts new leads into their company block.
"""

import json
from pathlib import Path
from typing import Dict, List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

LEADS_XLSX_FILE = Path("job_leads.xlsx")
TAB_NAME = "Job Leads"
HEADERS = ["Company", "CTC / Stipend", "Title", "Location", "Source", "URL", "Status"]


def _canon_key(title: str, url: str) -> str:
    return f"{(title or '').strip().lower()}|{(url or '').rstrip('/').strip().lower()}"


def update_leads_excel(matches: List[Dict[str, str]], xlsx_path: Path = LEADS_XLSX_FILE) -> int:
    """
    Create or update job_leads.xlsx from matched job dicts.
    Preserves existing Status values by canonical URL; groups by company lexicographically.
    Returns total rows written.
    """
    existing_status: Dict[str, str] = {}
    existing_rows: List[Dict[str, str]] = []

    if xlsx_path.exists():
        wb_old = openpyxl.load_workbook(xlsx_path, data_only=True)
        ws_old = wb_old[TAB_NAME] if TAB_NAME in wb_old.sheetnames else wb_old.active
        hdrs = [str(c.value or "").strip() for c in ws_old[1]]
        col_idx = {h: i for i, h in enumerate(hdrs)}
        for row in ws_old.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            url_val = str(row[col_idx["URL"]] or "").strip() if "URL" in col_idx else ""
            st_val = str(row[col_idx["Status"]] or "New").strip() if "Status" in col_idx else "New"
            comp_val = str(row[col_idx["Company"]] or "").strip() if "Company" in col_idx else ""
            title_val = str(row[col_idx["Title"]] or "").strip() if "Title" in col_idx else ""
            if url_val:
                ck = _canon_key(title_val, url_val)
                existing_status[ck] = st_val or "New"
                existing_rows.append({
                    "company": comp_val,
                    "ctc": str(row[col_idx.get("CTC / Stipend", 1)] or "").strip(),
                    "title": title_val,
                    "location": str(row[col_idx.get("Location", 3)] or "").strip(),
                    "source": str(row[col_idx.get("Source", 4)] or "").strip(),
                    "url": url_val,
                    "status": st_val or "New",
                })
        wb_old.close()

    merged: Dict[str, Dict[str, str]] = {}
    for r in existing_rows:
        merged[_canon_key(r["title"], r["url"])] = r

    for m in matches:
        u = str(m.get("url") or "").strip()
        t = str(m.get("title") or "").strip()
        ck = _canon_key(t, u)
        src = str(m.get("source_tag") or "").strip("[]") or ("Direct" if (m.get("source") or "direct") == "direct" else str(m.get("source")))
        merged[ck] = {
            "company": str(m.get("company") or "").strip(),
            "ctc": str(m.get("ctc") or "").strip(),
            "title": t,
            "location": str(m.get("location") or "").strip(),
            "source": src,
            "url": u,
            "status": existing_status.get(ck, "New"),
        }

    # Sort lexicographically by company (case-insensitive), then title
    ordered = sorted(merged.values(), key=lambda r: (r["company"].lower(), r["title"].lower(), r["url"].lower()))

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
    link_font = Font(name="Calibri", size=10, color="2563EB", underline="single")
    body_font = Font(name="Calibri", size=10, color="111827")
    bold_font = Font(name="Calibri", size=10, bold=True, color="111827")
    thin_side = Side(style="thin", color="E5E7EB")
    block_top_side = Side(style="thin", color="CBD5E1")

    prev_comp = None
    block_toggle = False
    for r_idx, item in enumerate(ordered, start=2):
        comp_low = item["company"].lower()
        is_new_block = comp_low != prev_comp
        if is_new_block:
            block_toggle = not block_toggle
            prev_comp = comp_low
        row_fill = fill_a if block_toggle else fill_b
        top_side = block_top_side if is_new_block else thin_side
        row_border = Border(top=top_side, bottom=thin_side, left=thin_side, right=thin_side)

        vals = [item["company"], item["ctc"], item["title"], item["location"], item["source"], item["url"], item["status"]]
        ws.append(vals)
        for c_idx in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill = row_fill
            cell.border = row_border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
            if c_idx == 1:
                cell.font = bold_font
            elif c_idx == 6 and item["url"].startswith("http"):
                cell.hyperlink = item["url"]
                cell.font = link_font
            else:
                cell.font = body_font
        ws.row_dimensions[r_idx].height = 20

    # Minimalistic Status dropdown
    dv = DataValidation(type="list", formula1='"New,Applied,Interviewing,Rejected,Closed"', allow_blank=False)
    ws.add_data_validation(dv)
    if ordered:
        dv.add(f"G2:G{len(ordered) + 1}")

    widths = [26, 18, 46, 28, 13, 44, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(xlsx_path)
    return len(ordered)


if __name__ == "__main__":
    latest = Path("reports/latest_matches.json")
    data = json.loads(latest.read_text(encoding="utf-8")) if latest.exists() else []
    cnt = update_leads_excel(data)
    print(f"[PASS] Wrote {cnt} rows to {LEADS_XLSX_FILE} (tab: '{TAB_NAME}')")
