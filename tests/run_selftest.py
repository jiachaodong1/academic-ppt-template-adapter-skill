#!/usr/bin/env python3
"""Synthetic end-to-end self-test for the academic-ppt-template-adapter Skill.

It generates a throw-away 4:3 template (python-pptx's built-in master/layouts),
a small Markdown paper, and a case.json, then runs the shipped pipeline with no
authored plan (auto_plan fallback) and checks that a real, editable deck and a
result.json are produced and every audit gate is non-failing.

The fixture is synthetic and is NOT a formal case result. Run:
  python3 tests/run_selftest.py [--skill DIR] [--keep]
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

PAPER = """# Adaptive Sampling for Low-Cost Water Quality Monitoring

A. Rivera, B. Chen, C. Okafor — Example University

## Abstract

Fixed monitoring schedules visit each site twice per season, so short contamination
peaks are missed. We evaluate a two-stage adaptive sampler on 240 sites over 12 weeks.
Adaptive sampling improved AUROC from 0.71 to 0.82 (p = 0.003) and detected 14 of 18
contamination events, versus 9 under a fixed schedule.

## 1 Introduction

Surface-water monitoring budgets cap the number of site visits. Operators need a
sampling policy that reallocates a fixed assay budget toward the sites most likely
to be contaminated now.

## 2 Methods

We monitored 240 river sites for 12 weeks. Each week a turbidity proxy is measured at
every site. Stage 2 sends full laboratory assays to the 25% highest-risk sites; the
total assay budget is 60 samples per week.

## 3 Results

Across 12 weeks the adaptive policy raised AUROC from 0.71 (95% CI 0.66-0.76) to 0.82
(0.78-0.86); p = 0.003. Detected contamination events rose from 9 to 14 of 18, and
cost per detected event fell by 18%.

## 4 Discussion

Gains are concentrated in wet weeks (+0.14 AUROC); dry-week gains are negligible
(+0.01, 95% CI crosses zero). The benefit depends on forecast quality.

## 5 Conclusion

A cheap weekly risk score can reallocate a fixed assay budget and detect more
contamination events without new laboratory capacity.
"""


def make_fixtures(root: Path):
    in_dir = root / "in"
    in_dir.mkdir(parents=True)
    (in_dir / "paper.md").write_text(PAPER, encoding="utf-8")
    (in_dir / "case.json").write_text(json.dumps({
        "case_id": "selftest-synthetic",
        "title": "Adaptive Sampling for Low-Cost Water Quality Monitoring",
        "audience": "interdisciplinary seminar",
        "duration_min": 8,
        "slide_count": 8,
    }, ensure_ascii=False, indent=1), encoding="utf-8")
    from pptx import Presentation
    prs = Presentation()
    prs.save(in_dir / "template.pptx")
    return in_dir


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--skill", default=str(Path(__file__).resolve().parent.parent))
    ap.add_argument("--keep", action="store_true")
    ap.add_argument("--static", action="store_true",
                    help="package checks only (no pptx/renderer needed)")
    args = ap.parse_args()
    skill = Path(args.skill).resolve()
    root = Path(tempfile.mkdtemp(prefix="academic-deck-selftest-"))
    checks = []

    def check(name, ok, detail=""):
        checks.append({"check": name, "status": "pass" if ok else "fail",
                       "detail": detail})
        return ok

    # 1. package contract
    files = [p for p in skill.rglob("*") if p.is_file()
             and "__pycache__" not in p.parts and ".git" not in p.parts]
    text_ext = {".py", ".md", ".json", ".txt", ".yaml", ".yml", ".svg", ".csv", ".tex"}
    bad = [str(p.relative_to(skill)) for p in files
           if p.suffix.lower() not in text_ext or b"\x00" in p.read_bytes()[:4096]]
    check("text_only", not bad, bad[:5])
    check("file_count<=50", len(files) <= 50, len(files))
    check("total<=2MB", sum(p.stat().st_size for p in files) <= 2 * 1024 * 1024,
          sum(p.stat().st_size for p in files))
    head = (skill / "SKILL.md").read_text(encoding="utf-8")[:2000]
    check("frontmatter", head.startswith("---") and "name:" in head
          and "description:" in head)
    compile_errors = []
    for p in files:
        if p.suffix == ".py":
            try:
                compile(p.read_text(encoding="utf-8"), str(p), "exec")
            except SyntaxError as e:
                compile_errors.append(f"{p}: {e}")
    check("python_compile", not compile_errors, compile_errors[:3])

    if args.static:
        summary = {"skill": str(skill), "fixture": "synthetic", "static": True,
                   "checks": checks,
                   "passed": sum(c["status"] == "pass" for c in checks),
                   "total": len(checks)}
        print(json.dumps(summary, ensure_ascii=False, indent=1))
        if not args.keep:
            import shutil
            shutil.rmtree(root, ignore_errors=True)
        return 0 if all(c["status"] == "pass" for c in checks) else 1

    # 2. synthetic end-to-end
    in_dir = make_fixtures(root)
    out_dir, work = root / "out", root / "work"
    cmd = [sys.executable, str(skill / "scripts" / "run_all.py"),
           "--input", str(in_dir), "--output", str(out_dir),
           "--work", str(work), "--case-id", "selftest-synthetic"]
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=900)
    check("pipeline_exit0", r.returncode == 0,
          (r.stdout[-600:] + r.stderr[-600:]).strip())
    result = {}
    if (out_dir / "result.json").exists():
        result = json.loads((out_dir / "result.json").read_text(encoding="utf-8"))
    check("result_json", bool(result.get("case_id") == "selftest-synthetic"),
          result.get("status"))
    check("deck_pptx", (out_dir / "deck.pptx").exists(),
          (out_dir / "deck.pptx").stat().st_size if (out_dir / "deck.pptx").exists() else 0)
    deck = result.get("deck") or {}
    check("slides>=5", int(deck.get("slide_count") or 0) >= 5, deck.get("slide_count"))
    gates = (result.get("checks") or {}).get("gates") or {}
    def gate_status(v):
        return v.get("status") if isinstance(v, dict) else str(v)
    fails = {k: gate_status(v) for k, v in gates.items()
             if str(gate_status(v)).lower() == "fail"}
    check("no_failing_gate", not fails, fails)
    check("readability_gate", "readability" in gates, list(gates))
    check("evidence_map", (out_dir / "evidence_map.md").exists())
    check("export_attempted", (out_dir / "render_report.json").exists(),
          (result.get("checks") or {}).get("render_status"))

    summary = {"skill": str(skill), "fixture": "synthetic", "temp": str(root),
               "checks": checks,
               "passed": sum(c["status"] == "pass" for c in checks),
               "total": len(checks),
               "result_status": result.get("status"),
               "gates": gates}
    print(json.dumps(summary, ensure_ascii=False, indent=1))
    ok = all(c["status"] == "pass" for c in checks)
    if not args.keep:
        import shutil
        shutil.rmtree(root, ignore_errors=True)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
