"""
Canary tests for job_watcher.py:
1. Unit assertions for role & location filters
2. Live assertions against reports/latest_matches.json (must catch key verified India roles,
   reject false positives like Quadeye US / RoadVision civil / Greensburg IN, and verify 0 collisions).
"""

import json
from pathlib import Path

from job_watcher import is_target_location, is_target_role


def main() -> None:
    # 1. Filter unit assertions
    assert is_target_role("Software Engineer Apprenticeship")
    assert is_target_role("AI Transformation Intern")
    assert is_target_role("Full Stack Development Intern")
    assert is_target_role("Cyber Security Engineer – Intern")
    assert is_target_role("SDE Intern")
    assert not is_target_role("Corporate Marketing Intern")
    assert not is_target_role("Senior Software Engineer")
    assert not is_target_role("junior road engineer civil intern")

    assert is_target_location("India, Multiple Locations", "https://apply.careers.microsoft.com/careers/job/1")
    assert is_target_location("Bengaluru, Karnataka, India", "https://job-boards.greenhouse.io/cloudsek/jobs/1")
    assert is_target_location("Remote", "https://example.com/jobs/1")
    assert not is_target_location("New York, NY", "https://example.com/jobs/1")
    assert not is_target_location("Greensburg, IN", "https://valeo.wd3.myworkdayjobs.com/valeo_jobs/job/Greensburg-IN/1")
    assert not is_target_location("Armenia, Yerevan, Armenia, Remote, Armenia", "https://nvidia.wd5.myworkdayjobs.com/1")
    assert not is_target_location("India", "https://www.quadeye.com/jobs/18/intern-quant-researcher-us")
    assert not is_target_location("", "https://example.com/jobs/1")

    # 2. Live fetched output assertions
    matches_path = Path("reports/latest_matches.json")
    if matches_path.exists():
        matches = json.loads(matches_path.read_text(encoding="utf-8"))
        companies = {m["company"] for m in matches}
        urls = [m["url"] for m in matches]
        titles = [m["title"].lower() for m in matches]

        for required in ("Microsoft", "PayPal", "Infilect", "CloudSEK", "Enterpret", "Seekho", "Alaan", "Amazon", "Target Corporation", "Thales", "Magna", "Park Place Technologies", "Nexvia Technologies"):
            assert required in companies, f"Expected {required} in live matches, got {sorted(companies)}"
        assert not any("project guidance" in t for t in titles), "Project guidance scam leaked!"

        assert not any("intern-quant-researcher-us" in u for u in urls), "Quadeye US leak!"
        assert not any("civil" in t for t in titles), "RoadVision civil leak!"
        assert not any("sonicai.jp" in u or "lever.co/olo" in u or "maintainx" in u for u in urls), "Collided domain leak!"
        assert not any(bad_u in u for u in urls for bad_u in ("arcesiumllc", "billcom", "greenhouse.io/national", "greenhouse.io/soci", "syneoshealth")), "Wrong-company collision leaked!"
        assert not any("/api/" in u for u in urls), "API URL leaked into matched jobs!"
        assert not any(bad in t for t in titles for bad in ("refer a candidate", "see all jobs", "explore more", "jobtype", "contracttype", "ph.d", "phd")), "CTA/facet/PhD title leaked!"
        assert not any(city in t for t in titles for city in ("scotland", "manchester", "atlanta", "houston", "minneapolis", "new orleans")), "Foreign city in title leaked!"
        assert not any(t.strip().isdigit() for t in titles), "Bare numeric title leaked!"
        print(f"[PASS] Live canary assertions passed on {len(matches)} matches across {len(companies)} companies!")
    else:
        print("[PASS] Unit canary assertions passed (run job_watcher.py --dry-run to generate latest_matches.json).")


if __name__ == "__main__":
    main()
