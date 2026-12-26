"""
Complete diagnostic telemetry layer for job_watcher.py.
Writes:
  - logs/all_companies_trace.jsonl (all 425 companies)
  - logs/scan_failures.jsonl (non-succeeded / zero-job / truncated)
  - logs/near_miss_dropped.jsonl (excluded_domain_or_keyword + location_rejected)
  - logs/run_history.jsonl (1 summary line per run, appended)
  - logs/failure_summary.txt (comprehensive human-readable report)
Redacts IPv4, IPv6, Bearer tokens, cookies, and Telegram secrets.
"""

import datetime
import json
import re
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional

LOGS_DIR = Path("logs")
ALL_TRACE_JSONL = LOGS_DIR / "all_companies_trace.jsonl"
FAILURES_JSONL = LOGS_DIR / "scan_failures.jsonl"
NEAR_MISS_JSONL = LOGS_DIR / "near_miss_dropped.jsonl"
RUN_HISTORY_JSONL = LOGS_DIR / "run_history.jsonl"
SUMMARY_TXT = LOGS_DIR / "failure_summary.txt"

IPV4_RE = re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")
IPV6_RE = re.compile(r"\b(?:[0-9a-fA-F]{1,4}:){3,7}[0-9a-fA-F]{1,4}\b")
BEARER_RE = re.compile(r"(Bearer\s+[A-Za-z0-9\-._~+/]+=*)", re.I)
TG_TOKEN_RE = re.compile(r"\b\d{8,12}:[A-Za-z0-9_-]{30,}\b")

EMBEDDED_ATS_PATTERNS = [
    "greenhouse.io", "lever.co", "ashbyhq.com", "myworkdayjobs.com",
    "smartrecruiters.com", "rippling.com", "workable.com", "recruitee.com",
    "personio.de", "teamtailor.com", "bamboohr.com", "breezy.hr",
    "pinpointhq.com", "gem.com", "oraclecloud.com", "zohorecruit.com",
    "keka.com", "freshteam.com", "successfactors.com", "eightfold.ai",
    "icims.com", "darwinbox.in", "phenompeople.com",
]


def redact_secrets(text: str) -> str:
    """Redact IPv4, IPv6, Bearer tokens, and Telegram bot tokens."""
    if not text:
        return ""
    text = IPV4_RE.sub("[REDACTED_IP]", text)
    text = IPV6_RE.sub("[REDACTED_IP6]", text)
    text = BEARER_RE.sub("Bearer [REDACTED]", text)
    text = TG_TOKEN_RE.sub("[REDACTED_TG_TOKEN]", text)
    return text


def redact_ips(text: str) -> str:
    return redact_secrets(text)


def safe_snippet(body: bytes, content_type: str, max_len: int = 400) -> str:
    """Decode text payload safely, strip script/style noise, collapse whitespace, redact secrets."""
    try:
        ct = (content_type or "").lower()
        if ct and not any(t in ct for t in ("text/", "json", "xml", "javascript")):
            return f"[binary:{ct}:{len(body)}B]"
        text = body[:16384].decode("utf-8", errors="replace")
        text = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", text, flags=re.S | re.I)
        text = re.sub(r"<[^>]+>", " ", text)
        text = redact_secrets(" ".join(text.split()))
        return text[:max_len]
    except Exception:
        return ""


def detect_waf_hint(status: Optional[int], headers: Dict[str, str], snippet: str) -> str:
    try:
        h_str = " ".join(f"{k}:{v}" for k, v in headers.items()).lower()
        s_low = (snippet or "").lower()
        if "vercel security checkpoint" in s_low:
            return "vercel_checkpoint"
        if "cf-ray" in headers or "cloudflare" in h_str or "cloudflare" in s_low:
            if "turnstile" in s_low or "captcha" in s_low:
                return "captcha"
            return "cloudflare"
        if "akamai" in h_str or "akamaighost" in h_str:
            return "akamai"
        if "imperva" in h_str or "incapsula" in h_str or "incapsula incident id" in s_low or "pardon our interruption" in s_low:
            return "imperva"
        if "datadome" in h_str or "datadome" in s_low:
            return "datadome"
        if "perimeterx" in h_str or "_px" in h_str:
            return "perimeterx"
        if "captcha" in s_low or "turnstile" in s_low or "verify you are human" in s_low:
            return "captcha"
        if "sign in" in s_low and ("password" in s_low or "login" in s_low):
            return "login_wall"
        return "none"
    except Exception:
        return "none"


def detect_js_shell(status: Optional[int], body: bytes, content_type: str) -> bool:
    try:
        if status != 200 or "html" not in (content_type or "").lower():
            return False
        raw = body[:65536].decode("utf-8", errors="replace")
        has_spa = any(m in raw for m in ("__NEXT_DATA__", 'id="root"', 'id="app"', "ng-app", "window.__"))
        if not has_spa:
            return False
        visible = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", raw, flags=re.S | re.I)
        visible = re.sub(r"<[^>]+>", " ", visible)
        visible = " ".join(visible.split())
        return len(visible) < 300
    except Exception:
        return False


def extract_headers_hint(headers: Any) -> Dict[str, Any]:
    keep = (
        "server", "cf-ray", "cf-mitigated", "retry-after", "x-ratelimit-remaining",
        "x-akamai-transformed", "x-frame-options", "location", "content-type",
    )
    out: Dict[str, Any] = {}
    set_cookie_cnt = 0
    try:
        for k, v in headers.items():
            kl = str(k).lower()
            if kl == "set-cookie":
                set_cookie_cnt += 1
            elif kl in keep or kl.startswith("x-akamai-"):
                out[kl] = redact_secrets(str(v)[:120])
        if set_cookie_cnt:
            out["set_cookie_count"] = set_cookie_cnt
    except Exception:
        pass
    return out


def extract_embedded_domains(html_bytes: bytes) -> List[str]:
    try:
        text = html_bytes[:131072].decode("utf-8", errors="replace").lower()
        return [d for d in EMBEDDED_ATS_PATTERNS if d in text][:15]
    except Exception:
        return []


def classify_category(layers_tried: List[Dict[str, Any]], js_shell: bool, outcome: str) -> str:
    if outcome == "zero_raw_jobs":
        return "js_shell_zero" if js_shell else "html_zero"
    if not layers_tried:
        return "other"
    last = layers_tried[-1]
    status = last.get("status")
    err_type = (last.get("error_type") or "").lower()
    err_msg = (last.get("error_msg") or "").lower()

    if status == 403:
        return "http_403"
    if status == 404:
        return "http_404"
    if status == 429:
        return "http_429"
    if status == 999:
        return "linkedin_999"
    if status and 400 <= status < 500:
        if "8190" in err_msg or "header" in err_msg:
            return "header_limit"
        return "http_4xx"
    if status and status >= 500:
        return "http_5xx"
    if "timeout" in err_type or "timeout" in err_msg:
        return "timeout"
    if "ssl" in err_type or "tls" in err_msg or "certificate" in err_msg:
        return "ssl_tls"
    if "8190" in err_msg or "header" in err_msg:
        return "header_limit"
    if "connector" in err_type or "dns" in err_msg or "getaddrinfo" in err_msg:
        return "dns_connect"
    if "json" in err_type:
        return "json_parse"
    return "other"


class FailureLogger:
    """Complete telemetry logger for all_companies_trace, scan_failures, near_miss_dropped, and failure_summary."""

    def __init__(self) -> None:
        LOGS_DIR.mkdir(parents=True, exist_ok=True)
        self._trace_fp = ALL_TRACE_JSONL.open("w", encoding="utf-8")
        self._fail_fp = FAILURES_JSONL.open("w", encoding="utf-8")
        self._near_fp = NEAR_MISS_JSONL.open("w", encoding="utf-8")
        self.all_records: List[Dict[str, Any]] = []
        self.records: List[Dict[str, Any]] = []
        self.near_misses: List[Dict[str, Any]] = []

    def log_trace(self, record: Dict[str, Any]) -> None:
        try:
            self.all_records.append(record)
            self._trace_fp.write(json.dumps(record, ensure_ascii=False) + "\n")
        except Exception:
            pass

    def log(self, record: Dict[str, Any]) -> None:
        try:
            self.records.append(record)
            self._fail_fp.write(json.dumps(record, ensure_ascii=False) + "\n")
        except Exception:
            pass

    def log_near_miss(self, record: Dict[str, Any]) -> None:
        try:
            self.near_misses.append(record)
            self._near_fp.write(json.dumps(record, ensure_ascii=False) + "\n")
        except Exception:
            pass

    def close(self) -> None:
        for fp in (self._trace_fp, self._fail_fp, self._near_fp):
            try:
                fp.flush()
                fp.close()
            except Exception:
                pass

    def write_summary(
        self,
        total_companies: int,
        canonical_counts: Counter,
        layer_counts: Counter,
        browser_required_count: int,
        succeeded_india: int,
        runtime_sec: float,
        drift_info: Optional[Dict[str, Any]] = None,
    ) -> None:
        watchlist_recs = [r for r in self.records if r.get("outcome") == "manual_watchlist"]
        actionable_recs = [r for r in self.records if r.get("outcome") != "manual_watchlist"]
        cat_counts = Counter(r.get("category", "other") for r in actionable_recs)
        waf_counts = Counter(r.get("waf_hint", "none") for r in actionable_recs)

        total_pages = sum((r.get("pagination") or {}).get("pages_fetched", 0) for r in self.all_records)
        total_raw_unique = sum((r.get("pagination") or {}).get("raw_unique_jobs", 0) for r in self.all_records)
        truncated_cnt = sum(
            1 for r in self.all_records
            if (r.get("pagination") or {}).get("stop_reason") in ("truncated_by_cap", "truncated_by_error", "rate_limited", "timeout")
        )

        slowest = sorted(self.all_records, key=lambda r: r.get("elapsed_total_ms", 0), reverse=True)[:25]
        nm_counts = Counter(r.get("reason", "unknown") for r in self.near_misses)

        canonical_order = [
            "verified_api_or_feed", "verified_playwright_dom", "clean_html",
            "valid_empty_board", "valid_empty_for_interns", "board_disabled",
            "manual_watchlist", "needs_web_search", "actionable_failures",
        ]
        lines = [
            "=== RUN TOTALS (CANONICAL STATUS) ===",
            f"total_companies: {total_companies}",
            f"sum_canonical_statuses: {sum(canonical_counts.values())}",
        ]
        for st in canonical_order:
            lines.append(f"  {st}: {canonical_counts.get(st, 0)}")
        lines.extend([
            f"succeeded_with_india_matches: {succeeded_india}",
            f"browser_required_count: {browser_required_count}",
            f"total_pages_fetched: {total_pages}",
            f"total_raw_unique_jobs: {total_raw_unique}",
            f"truncated_or_partial_boards: {truncated_cnt}",
            f"known_watchlist_logged: {len(watchlist_recs)}",
            f"total_runtime_sec: {runtime_sec:.1f}",
            "",
            "=== SUCCEEDED BY ATS / LAYER ===",
        ])
        for k, v in layer_counts.most_common():
            lines.append(f"  {k}: {v}")

        lines.extend(["", "=== TOP 25 SLOWEST COMPANIES ==="])
        for r in slowest:
            pg = (r.get("pagination") or {}).get("pages_fetched", 0)
            lines.append(f"  {r['company']}: {r.get('elapsed_total_ms', 0)}ms | {r.get('winning_layer')} | pages={pg}")

        if drift_info:
            lines.extend(["", "=== DRIFT VS PREV_COUNTS ==="])
            lines.append(f"  dropped_to_zero (>=5->0): {drift_info.get('dropped_to_zero', [])}")

        lines.extend(["", "=== ACTIONABLE FAILURES & ZERO-JOB BY CATEGORY ==="])
        for k, v in cat_counts.most_common():
            lines.append(f"  {k}: {v}")

        lines.extend(["", "=== BREAKDOWN BY WAF HINT ==="])
        for k, v in waf_counts.most_common():
            lines.append(f"  {k}: {v}")

        lines.extend(["", "=== NEAR MISS DROPPED SUMMARY ==="])
        for k, v in nm_counts.most_common():
            lines.append(f"  {k}: {v}")

        lines.extend(["", "=== ACTIONABLE FAILED / ZERO-JOB COMPANIES ==="])
        for r in actionable_recs:
            primary_st = r.get("primary_status")
            last = r["layers_tried"][-1] if r.get("layers_tried") else {}
            http_err = primary_st or last.get("status") or last.get("error_type") or "none"
            short_msg = redact_secrets(last.get("error_msg") or last.get("body_snippet") or "")[:100]
            emb = ",".join(r.get("embedded_domains") or [])
            lines.append(
                f"[{r['category']} | {r['detected_ats']} | primary={http_err} | "
                f"{r['waf_hint']} | {r['js_shell_hint']}] "
                f"{r['company']} | {r['final_url']} | {short_msg} | {emb}"
            )

        SUMMARY_TXT.write_text("\n".join(lines), encoding="utf-8")

        run_rec = {
            "timestamp": datetime.datetime.utcnow().isoformat() + "Z",
            "total_companies": total_companies,
            "canonical_counts": dict(canonical_counts),
            "total_pages_fetched": total_pages,
            "total_raw_unique_jobs": total_raw_unique,
            "truncated_boards": truncated_cnt,
            "runtime_sec": round(runtime_sec, 1),
        }
        with RUN_HISTORY_JSONL.open("a", encoding="utf-8") as rfp:
            rfp.write(json.dumps(run_rec) + "\n")
