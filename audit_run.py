import json
import math
import re
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
MATCHES_FILE = BASE_DIR / "reports" / "latest_matches.json"
TRACE_FILE = BASE_DIR / "logs" / "all_companies_trace.jsonl"
NEAR_MISS_FILE = BASE_DIR / "logs" / "near_miss_dropped.jsonl"
SUMMARY_FILE = BASE_DIR / "logs" / "failure_summary.txt"

PHD_RE = re.compile(r"(?i)(?<![a-z])(ph[\s.\-]*d|d\.?phil|doctoral|post[- ]?doc)(?![a-z])")
FOREIGN_LOC_RE = re.compile(
    r"(?i)\b(united\s+states|usa|u\.s\.a|uk|united\s+kingdom|england|scotland|"
    r"london|manchester|leeds|birmingham|bristol|canada|toronto|vancouver|"
    r"germany|berlin|munich|france|paris|netherlands|amsterdam|ireland|dublin|"
    r"singapore|australia|sydney|melbourne|japan|tokyo|china|shanghai|beijing|shenzhen|"
    r"taiwan|taipei|twn|lund|sweden|raanana|israel|tel\s*aviv|sophia\s+antipolis|"
    r"armenia|yerevan|poland|warsaw|romania|spain|madrid|barcelona|"
    r"italy|milan|catania|brazil|mexico|mex|guadalajara|budapest|hungary|"
    r"lviv|ukraine|malaysia|bayan\s+lepas|cambridge|sheffield|slough|galway|seoul|korea|"
    r"atlanta|houston|minneapolis|nashville|san\s+antonio|new\s+orleans|florida|palm\s+bay|"
    r"bay\s+area|new\s+york|california|texas|seattle|austin|boston|chicago)\b"
)
INDIA_LOC_RE = re.compile(
    r"(?i)\b(india|ind|bengaluru|bangalore|hyderabad|pune|chennai|gurugram|"
    r"gurgaon|noida|delhi|ncr|mumbai|kolkata|ahmedabad|kochi|indore|jaipur|"
    r"coimbatore|thiruvananthapuram|trivandrum|chandigarh|nagpur|visakhapatnam|"
    r"vadodara|bhubaneswar|pallavaram|ambattur|sholinganallur|siruseri|"
    r"kanchipuram|hosur|mysuru|mysore|mangaluru|mangalore|trichy|madurai|"
    r"vijayawada|guntur|guwahati|surat|lucknow|patna|dehradun|mohali|"
    r"panchkula|faridabad|ghaziabad|greater\s+noida|navi\s+mumbai|thane|"
    r"pimpri|chinchwad|kalyani|durgapur)\b"
)


def load_jsonl(path: Path):
    rows = []
    if not path.exists():
        return rows
    with path.open("r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line:
                rows.append(json.loads(line))
    return rows


def main():
    errors = []
    if not MATCHES_FILE.exists():
        print(f"[FAIL] Missing {MATCHES_FILE}")
        sys.exit(1)
    if not TRACE_FILE.exists():
        print(f"[FAIL] Missing {TRACE_FILE}")
        sys.exit(1)
    if not SUMMARY_FILE.exists():
        print(f"[FAIL] Missing {SUMMARY_FILE}")
        sys.exit(1)

    matches = json.loads(MATCHES_FILE.read_text(encoding="utf-8"))
    traces = load_jsonl(TRACE_FILE)
    near_misses = load_jsonl(NEAR_MISS_FILE)
    summary_text = SUMMARY_FILE.read_text(encoding="utf-8")

    trace_by_company = {t.get("company"): t for t in traces if t.get("company")}

    # --- Gate 1: Zero PhD leaks ---
    g1_fails = []
    for m in matches:
        title = m.get("title", "")
        url = m.get("url", "")
        if PHD_RE.search(title) or PHD_RE.search(url):
            g1_fails.append(f"{m.get('company')} | {title} | {url}")
    if g1_fails:
        errors.append(f"Gate 1 (Zero PhD leaks): {len(g1_fails)} leaked -> {g1_fails[:5]}")

    # --- Gate 2: Zero US/UK/foreign leaks ---
    g2_fails = []
    for m in matches:
        loc = m.get("location", "")
        title = m.get("title", "")
        url = m.get("url", "")
        norm_url = re.sub(r"[_\-/]+", " ", re.sub(r"^https?://[^/]+/(?:us/en|en-us|en-gb)/", "/", url, flags=re.I))
        if FOREIGN_LOC_RE.search(loc) and not INDIA_LOC_RE.search(loc):
            g2_fails.append(f"{m.get('company')} | {title} | loc={loc}")
        elif FOREIGN_LOC_RE.search(title) and not INDIA_LOC_RE.search(loc):
            g2_fails.append(f"{m.get('company')} | {title} (foreign in title) | loc={loc}")
        elif FOREIGN_LOC_RE.search(norm_url) and not INDIA_LOC_RE.search(norm_url):
            g2_fails.append(f"{m.get('company')} | {title} (foreign in URL) | url={url}")
        elif "/job/remote/" in url.lower() and not INDIA_LOC_RE.search(loc):
            g2_fails.append(f"{m.get('company')} | {title} (/job/Remote/ unverified) | loc={loc} | {url}")
    if g2_fails:
        errors.append(f"Gate 2 (Zero US/UK remote leaks): {len(g2_fails)} leaked -> {g2_fails[:5]}")

    # --- Gate 3: Canaries present ---
    def has_match(company_sub, title_or_url_sub, min_count=1):
        cnt = 0
        for m in matches:
            if company_sub.lower() in m.get("company", "").lower():
                hay = f"{m.get('title', '')} {m.get('url', '')}".lower()
                if title_or_url_sub.lower() in hay:
                    cnt += 1
        return cnt >= min_count

    g3_fails = []
    if not has_match("Amazon", "10627794"):
        g3_fails.append("Amazon (10627794)")
    if not has_match("GE HealthCare", "graduate engineer trainee"):
        g3_fails.append("GE HealthCare (Bengaluru GET)")
    if not has_match("Thales", "", min_count=3):
        g3_fails.append("Thales (x3 Bangalore)")
    if not has_match("Valeo", "REQ2025061319"):
        g3_fails.append("Valeo (REQ2025061319)")
    if not has_match("Target", "Apprentice - Technology"):
        g3_fails.append("Target (Apprentice - Technology)")
    if not has_match("Airbus", "Retrofit Solutions Associate Engineer - Intern"):
        g3_fails.append("Airbus (Retrofit Solutions Associate Engineer - Intern)")
    if not (has_match("GE Vernova", "dt intern") and any(
        "ge vernova" in m.get("company", "").lower() and "pallavaram" in m.get("location", "").lower()
        for m in matches
    )):
        g3_fails.append("GE Vernova (DT Intern + Bengaluru + Pallavaram)")
    if not has_match("Microsoft", "Software Engineer Apprenticeship"):
        g3_fails.append("Microsoft (Software Engineer Apprenticeship)")
    # Check Fynd non-/api/ URL
    fynd_matches = [m for m in matches if m.get("company", "").lower() == "fynd"]
    if not fynd_matches or any("/api/" in m.get("url", "").lower() for m in fynd_matches):
        g3_fails.append("Fynd (non-/api/ URL)")
    if g3_fails:
        errors.append(f"Gate 3 (Canaries present): missing -> {g3_fails}")

    # --- Gate 4: No truncation & reasonable runtime ---
    g4_fails = []
    truncated = []
    for t in traces:
        sr = (t.get("pagination") or {}).get("stop_reason", "")
        if sr in ("truncated_by_cap", "truncated_by_error", "timeout", "rate_limited"):
            # Only flag as truncated if it actually affects completeness or was marked truncated
            if sr in ("truncated_by_cap", "truncated_by_error") or "truncated" in sr:
                truncated.append(f"{t.get('company')} ({sr})")
    m_trunc = re.search(r"truncated_or_partial_boards:\s*(\d+)", summary_text)
    if m_trunc and int(m_trunc.group(1)) > 0:
        g4_fails.append(f"truncated_or_partial_boards={m_trunc.group(1)}")
    if truncated:
        g4_fails.append(f"truncated traces={truncated[:5]}")
    m_rt = re.search(r"total_runtime_sec:\s*([\d.]+)", summary_text)
    if not m_rt:
        g4_fails.append("missing total_runtime_sec in failure_summary.txt")
    else:
        rt = float(m_rt.group(1))
        if rt >= 360.0:
            g4_fails.append(f"total_runtime_sec={rt} >= 360")
    if g4_fails:
        errors.append(f"Gate 4 (No truncation & runtime < 360s): {g4_fails}")

    # --- Gate 5: No Workday over-fetching ---
    g5_fails = []
    for t in traces:
        if t.get("winning_layer") == "workday":
            pag = t.get("pagination") or {}
            if not pag.get("facets_india_applied", False):
                api_total = pag.get("api_total_reported")
                pages = pag.get("pages_fetched") or 0
                if api_total is not None and 0 < api_total < 2000:
                    max_allowed = math.ceil(api_total / 20) + 5
                    if pages > max_allowed:
                        g5_fails.append(
                            f"{t.get('company')} (api_total={api_total}, pages={pages} > {max_allowed})"
                        )
    if g5_fails:
        errors.append(f"Gate 5 (No Workday over-fetching): {len(g5_fails)} boards -> {g5_fails[:5]}")

    # --- Gate 6: Shared-tenant cache active ---
    g6_fails = []
    dup_companies = [
        "Discover Financial",
        "Juniper Networks",
        "VMware",
        "Oracle Health",
        "National Instruments",
        "TIBCO",
        "Micron Technology",
    ]
    for dc in dup_companies:
        t = trace_by_company.get(dc)
        if not t:
            g6_fails.append(f"{dc} (missing from trace)")
        else:
            ms = t.get("elapsed_total_ms", 999999)
            if ms >= 2000:
                g6_fails.append(f"{dc} ({ms}ms >= 2000ms)")
    if g6_fails:
        errors.append(f"Gate 6 (Shared-tenant cache < 2000ms): {g6_fails}")

    # --- Gate 7: Zero skipped checks ---
    g7_fails = []
    # Quadeye detail pages fetched (not dropped with location="", excluding intentional -us/-uk slugs)
    quadeye_nm = [
        nm for nm in near_misses
        if nm.get("company", "").lower() == "quadeye"
        and not (nm.get("location") or "").strip()
        and not re.search(r"-(?:us|usa|uk)\b", nm.get("url", ""), re.I)
    ]
    if quadeye_nm:
        g7_fails.append(f"Quadeye dropped with empty location ({len(quadeye_nm)} rows)")

    # Unity Technologies NOT returning "positions"
    unity_t = trace_by_company.get("Unity Technologies")
    if unity_t:
        samp = (unity_t.get("samples") or {}).get("raw_sample_titles") or []
        if any(s.strip().lower() == "positions" for s in samp):
            g7_fails.append("Unity Technologies returned 'positions'")

    # Bare-title detail fetches
    bare_cos = ["American Express", "NXP Semiconductors", "GlobalFoundries", "Honeywell", "Hewlett Packard Enterprise (HPE)", "HP Inc", "Emerson"]
    # Check if any of these had bare intern/apprentice in near_miss or trace without detail_fetches_made > 0
    bare_re = re.compile(r"^(?:(?:college|external|technical)\s+)?(?:intern|internship|apprentice|apprenticeship|intern/?\s*trainee)(?:\s*\(.*\))?$", re.I)
    for nm in near_misses:
        comp = nm.get("company", "")
        if any(bc.lower() in comp.lower() or comp.lower() in bc.lower() for bc in ["American Express", "NXP", "GlobalFoundries", "Honeywell", "HPE", "HP Inc", "Emerson"]):
            if bare_re.match((nm.get("title") or "").strip()):
                t = trace_by_company.get(comp, {})
                if ((t.get("pagination") or {}).get("detail_fetches_made") or 0) <= 0:
                    g7_fails.append(f"{comp} bare title '{nm.get('title')}' had detail_fetches_made=0")
                    break

    # IsoCode Labs
    iso_t = trace_by_company.get("IsoCode Labs")
    health_status_by_co = {}
    health_file = BASE_DIR / "reports" / "health_report.csv"
    if health_file.exists():
        import csv
        with health_file.open("r", encoding="utf-8") as hf:
            for row in csv.DictReader(hf):
                health_status_by_co[row.get("company", "")] = row.get("status", "")
    if not iso_t:
        g7_fails.append("IsoCode Labs missing from trace")
    else:
        iso_raw = ((iso_t.get("pagination") or {}).get("raw_unique_jobs") or 0)
        iso_st = iso_t.get("canonical_status") or health_status_by_co.get("IsoCode Labs", "")
        if iso_raw <= 0 and iso_st not in ("valid_empty_board", "valid_empty_for_interns"):
            g7_fails.append(f"IsoCode Labs raw={iso_raw}, status={iso_st}")

    if g7_fails:
        errors.append(f"Gate 7 (Zero skipped checks): {g7_fails}")

    # --- Gate 8: Logging integrity ---
    g8_fails = []
    m_sum = re.search(r"sum_canonical_statuses:\s*(\d+)", summary_text)
    if not m_sum or int(m_sum.group(1)) != 425:
        g8_fails.append(f"sum_canonical_statuses={m_sum.group(1) if m_sum else 'missing'} != 425")
    if len(traces) != 425:
        g8_fails.append(f"trace count={len(traces)} != 425")

    bad_funnel = [
        t.get("company") for t in traces
        if len((t.get("filter_funnel") or {}).keys()) < 4
    ]
    if bad_funnel:
        g8_fails.append(f"filter_funnel < 4 keys on {len(bad_funnel)} rows (e.g. {bad_funnel[:3]})")

    bad_stop = [
        t.get("company") for t in traces
        if t.get("winning_layer") == "none" and (t.get("pagination") or {}).get("stop_reason") == "exhausted"
    ]
    if bad_stop:
        g8_fails.append(f"winning_layer=='none' with stop_reason=='exhausted' on {len(bad_stop)} rows (e.g. {bad_stop[:3]})")

    if g8_fails:
        errors.append(f"Gate 8 (Logging integrity): {g8_fails}")

    # --- Gate 9: Zero cross-company cache collisions (ALL layers) ---
    import urllib.parse
    KNOWN_SHARED_TENANTS = {
        frozenset({"Capital One", "Discover Financial"}),
        frozenset({"Hewlett Packard Enterprise", "Juniper Networks"}),
        frozenset({"Broadcom", "VMware"}),
        frozenset({"Oracle", "Oracle Health"}),
        frozenset({"Citrix", "TIBCO"}),
        frozenset({"Micron India", "Micron Technology"}),
        frozenset({"Cisco", "Splunk"}),
        frozenset({"Ansys", "Synopsys"}),
        frozenset({"Emerson", "National Instruments"}),
        frozenset({"Qlik", "Talend"}),
    }
    g9_fails = []
    gh_by_final = {}
    sig_groups = {}
    for t in traces:
        comp = t.get("company", "")
        layer = t.get("winning_layer", "")
        req_u = t.get("request_url", "")
        raw_cnt = (t.get("pagination") or {}).get("raw_unique_jobs") or 0
        samp = tuple((t.get("samples") or {}).get("raw_sample_titles") or [])

        if layer == "greenhouse":
            p = urllib.parse.urlparse(req_u)
            qs = urllib.parse.parse_qs(p.query)
            parts = [x for x in p.path.strip("/").split("/") if x]
            token = (qs["for"][0] if "embed/job_board" in p.path and "for" in qs else (parts[0] if parts else req_u)).lower()
            fin_u = (t.get("final_url") or "").lower()
            if fin_u in gh_by_final and gh_by_final[fin_u][0] != token:
                g9_fails.append(f"{comp} ({token}) shared final_url {fin_u} with {gh_by_final[fin_u][1]} ({gh_by_final[fin_u][0]})")
            else:
                gh_by_final[fin_u] = (token, comp)

        if raw_cnt > 0 and samp:
            sig = (raw_cnt, samp)
            sig_groups.setdefault(sig, []).append((comp, layer, req_u))

    for sig, items in sig_groups.items():
        if len(items) <= 1:
            continue
        names = [x[0] for x in items]
        for i in range(len(items)):
            for j in range(i + 1, len(items)):
                c1, l1, u1 = items[i]
                c2, l2, u2 = items[j]
                if frozenset({c1, c2}) not in KNOWN_SHARED_TENANTS and u1 != u2:
                    g9_fails.append(f"{c1} ({l1}) and {c2} ({l2}) identical raw={sig[0]} sample={sig[1]}")

    if g9_fails:
        errors.append(f"Gate 9 (No cross-company collisions): {g9_fails[:5]}")

    # --- Gate 10: Zero Workday 429 failures (traces + scan_failures) & actionable_failures <= 10 ---
    g10_fails = []
    scan_fails_file = BASE_DIR / "logs" / "scan_failures.jsonl"
    scan_fails = load_jsonl(scan_fails_file)
    wd_429_sf = {
        sf.get("company") for sf in scan_fails
        if (sf.get("category") == "http_429" or "429" in str((sf.get("layers_tried") or [{}])[-1].get("status", "")))
        and ("workday" in sf.get("detected_ats", "").lower() or "myworkdayjobs.com" in sf.get("final_url", "").lower())
    }
    wd_429_tr = {
        t.get("company") for t in traces
        if t.get("effective_http_status") == 429
        and ("workday" in (t.get("winning_layer") or "").lower() or "myworkdayjobs.com" in (t.get("request_url") or "").lower())
    }
    wd_429 = sorted(wd_429_sf | wd_429_tr)
    if wd_429:
        g10_fails.append(f"workday_429_count={len(wd_429)} -> {wd_429}")
    m_act = re.search(r"actionable_failures:\s*(\d+)", summary_text)
    act_cnt = int(m_act.group(1)) if m_act else 999
    if act_cnt > 10:
        g10_fails.append(f"actionable_failures={act_cnt} > 10")
    if g10_fails:
        errors.append(f"Gate 10 (Zero Workday 429 & actionable <= 10): {g10_fails}")

    # --- Gate 11: No Fake-Green Stubs ---
    fake_stub_re = re.compile(
        r"(?i)(?:^test$|continue reading|sign up in just|find my new role|"
        r"job openings$|interns & grads$|disciplines$|job xml-feed|"
        r"explore careers at .* office|^life at |workplace diversity|"
        r"employee resource groups|india \d+ open roles?|economic times|"
        r"india today|ambitionbox|kantar brandz|^internships?$|^culture$|^alumni$|"
        r"^full time positions$|^jobs in india (?:physical|virtual)$|"
        r"assessed internships?|trainee program graduates europe|"
        r"d\.?\s*e\.?\s*shaw india website|south east asia and india|"
        r"^university$|^meet seagate$|^hiring process$|^university programs?$|"
        r"^data$|^legal$|general inspection audit consulting|our professions)"
    )
    g11_fails = []
    for t in traces:
        raw_cnt = (t.get("pagination") or {}).get("raw_unique_jobs") or 0
        if raw_cnt > 0:
            samp = (t.get("samples") or {}).get("raw_sample_titles") or []
            bad_s = [s for s in samp if fake_stub_re.search(s.strip())]
            if bad_s:
                g11_fails.append(f"{t.get('company')} (raw={raw_cnt}, sample={bad_s[0]})")
    if g11_fails:
        errors.append(f"Gate 11 (No Fake-Green Stubs): {len(g11_fails)} boards -> {g11_fails[:8]}")

    # --- Gate 12: No Silent Caps on Oracle Cloud (>1500) or pre-filter Sitemaps ---
    g12_fails = []
    for t in traces:
        comp = t.get("company", "")
        layer = t.get("winning_layer", "")
        pag = t.get("pagination") or {}
        api_tot = pag.get("api_total_reported")
        raw_cnt = pag.get("raw_unique_jobs") or 0
        queries_run = pag.get("queries_run") or []
        if layer == "oraclecloud" and api_tot is not None and api_tot > 1500:
            if not pag.get("facets_india_applied") and not queries_run:
                g12_fails.append(f"{comp} Oracle api_total={api_tot} without India facet/keyword scoping")
        if layer == "sitemap" and raw_cnt == 500 and not pag.get("api_total_reported"):
            g12_fails.append(f"{comp} Sitemap hit legacy 500 cap without full parse")
    if g12_fails:
        errors.append(f"Gate 12 (No Silent Caps on Oracle Cloud / Sitemaps): {g12_fails}")

    # --- Gate 13: Full 425 Accounting & Optional Run A vs Run B Parity ---
    import csv
    g13_fails = []
    hrows = list(csv.DictReader((BASE_DIR / "reports" / "health_report.csv").open("r", encoding="utf-8"))) if (BASE_DIR / "reports" / "health_report.csv").exists() else []
    if len(hrows) != 425:
        g13_fails.append(f"health_report.csv rows={len(hrows)} != 425")
    if len(traces) != 425:
        g13_fails.append(f"traces={len(traces)} != 425")
    if len(sys.argv) >= 3 and sys.argv[1] == "--compare":
        prev_snap = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
        curr_ids = sorted(m.get("url", "") + "|" + m.get("title", "") for m in matches)
        prev_ids = sorted(prev_snap.get("matched_keys", []))
        if curr_ids != prev_ids:
            g13_fails.append(
                f"Run parity mismatch: added={sorted(set(curr_ids)-set(prev_ids))[:5]} dropped={sorted(set(prev_ids)-set(curr_ids))[:5]}"
            )
    if g13_fails:
        errors.append(f"Gate 13 (425 Accounting & Parity): {g13_fails}")

    # --- Gate 14: Aggregators Integrity & Hygiene ---
    g14_fails = []
    agg_trace_file = BASE_DIR / "logs" / "aggregators_trace.jsonl"
    if not agg_trace_file.exists():
        g14_fails.append("Missing logs/aggregators_trace.jsonl")
    else:
        agg_traces = load_jsonl(agg_trace_file)
        if not agg_traces:
            g14_fails.append("logs/aggregators_trace.jsonl is empty")
        allowed_st = {"ok", "waf_or_auth_walled", "rate_limited"}
        bad_src = [f"{t.get('source')}({t.get('status')})" for t in agg_traces if t.get("status") not in allowed_st]
        if bad_src:
            g14_fails.append(f"Unexpected aggregator statuses: {bad_src}")

    from aggregators import MIN_AGGREGATOR_STIPEND_INR, SPAM_TEXT_RE, normalize_company_norm, normalize_title_norm
    from job_watcher import is_target_role

    direct_pairs = set()
    agg_matches = []
    for m in matches:
        src = m.get("source") or "direct"
        if src == "direct":
            direct_pairs.add((normalize_company_norm(m.get("company", "")), normalize_title_norm(m.get("title", ""))))
        else:
            agg_matches.append(m)

    for am in agg_matches:
        t = am.get("title", "")
        co = am.get("company", "")
        st_txt = am.get("ctc", "")
        st_inr = am.get("stipend_inr")
        if SPAM_TEXT_RE.search(f"{t} {st_txt} {co}"):
            g14_fails.append(f"Aggregator spam match leaked: {co} | {t} | {st_txt}")
        if st_inr is not None and st_inr < MIN_AGGREGATOR_STIPEND_INR:
            g14_fails.append(f"Aggregator below stipend floor ({st_inr} < {MIN_AGGREGATOR_STIPEND_INR}): {co} | {t}")
        if not is_target_role(t, company=co):
            g14_fails.append(f"Aggregator non-target role leaked: {co} | {t}")
        if (normalize_company_norm(co), normalize_title_norm(t)) in direct_pairs:
            g14_fails.append(f"Direct-ATS duplicate leaked from aggregator: {co} | {t}")

    if g14_fails:
        errors.append(f"Gate 14 (Aggregators Integrity & Hygiene): {g14_fails[:6]}")

    if errors:
        print("=== AUDIT_RUN FAILED ===")
        for e in errors:
            print("  [FAIL]", e)
        sys.exit(1)
    else:
        print("=== AUDIT_RUN PASSED (ALL 14 GATES) ===")
        print(f"Matches: {len(matches)} | Direct traces: {len(traces)} | Aggregator matches: {len(agg_matches)} | Near-misses: {len(near_misses)}")
        sys.exit(0)


if __name__ == "__main__":
    main()
