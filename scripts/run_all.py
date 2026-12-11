#!/usr/bin/env python3
"""End-to-end driver: inputs -> template profile -> source index -> plan -> build ->
render -> audit -> evidence map -> result.json.

It is deterministic and does not call an LLM. The agent (or a user) must supply a
content plan for the paper path; the starting-deck path can generate one
automatically. Every step's command, return code and stderr is recorded.

Usage:
  python3 run_all.py --input /input --output /app/output --work /app/work \
      --plan /app/work/plan.json [--template t.pptx] [--starting-deck old.pptx]
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

HERE = Path(__file__).resolve().parent


def call(script, args, env=None):
    cmd = [sys.executable, str(HERE / script)] + [str(a) for a in args]
    rec = dk.run(cmd, timeout=600, env=env)
    rec["script"] = script
    return rec


def discover_case_id(input_dir, case_json):
    if case_json:
        for key in ("case_id", "id", "caseId"):
            if case_json.get(key):
                return str(case_json[key])
    return Path(input_dir).resolve().name or "case"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--output", default="/app/output")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--plan", default=None)
    ap.add_argument("--template", default=None)
    ap.add_argument("--starting-deck", default=None)
    ap.add_argument("--source-index", default=None)
    ap.add_argument("--soffice", default=None)
    ap.add_argument("--case-id", default=None)
    ap.add_argument("--skip-render", action="store_true")
    args = ap.parse_args()
    out = Path(args.output)
    work = Path(args.work)
    out.mkdir(parents=True, exist_ok=True)
    work.mkdir(parents=True, exist_ok=True)
    env = dict(os.environ)
    if args.soffice:
        env["PPTX_SOFFICE"] = args.soffice
    steps = []
    warnings = []

    # 1. discovery
    rec = call("discover_inputs.py", ["--input", args.input,
                                      "--out", work / "inputs.json",
                                      "--case-id", args.case_id or ""])
    steps.append(rec)
    inputs = dk.jload(work / "inputs.json", {}) or {}
    case_json = inputs.get("case_json") or {}
    case_id = args.case_id or discover_case_id(args.input, case_json)
    if rec["returncode"] != 0:
        warnings.append("input discovery failed; see inputs.json/logs")

    template = args.template
    if not template and inputs.get("template"):
        template = inputs["template"]["path"]
    starting = args.starting_deck
    if not starting and inputs.get("starting_deck"):
        starting = inputs["starting_deck"]["path"]
    if not template and starting:
        template = starting
        warnings.append("no template identified; using the starting deck's layouts "
                        "as the target template")
    if not template:
        result = {"case_id": case_id, "status": "failed", "summary":
                  "No .pptx template found. Pass --template or provide one in /input.",
                  "steps": steps, "warnings": warnings}
        dk.jdump(out / "result.json", result)
        print("failed: no template", file=sys.stderr)
        sys.exit(1)

    # 2. template profile
    steps.append(call("template_introspect.py",
                      ["--template", template, "--out", work / "template_profile.json",
                       "--md-out", work / "template_profile.md"]))

    # 3. source index
    sources = [p["path"] for p in inputs.get("pdfs", [])]
    for t in inputs.get("texts", []):
        name = Path(t["path"]).name.lower()
        if name in ("task.md", "case.json", "readme.md", "instructions.md"):
            continue
        if Path(t["path"]).suffix.lower() in (".md", ".tex", ".txt", ".docx", ".csv"):
            sources.append(t["path"])
    if args.source_index:
        si_path = Path(args.source_index)
        steps.append({"script": "source_index.py", "returncode": 0,
                      "stdout": "using supplied source index", "stderr": ""})
    else:
        si_path = work / "source_index.json"
        si_args = ["--input", args.input, "--out", si_path,
                   "--text-out", work / "source_text.md",
                   "--figures-dir", work / "figures", "--case-id", case_id]
        if sources:
            si_args += ["--sources"] + sources
            steps.append(call("source_index.py", si_args))
        else:
            dk.jdump(si_path, {"case_id": case_id, "sources": [],
                               "caption_count": 0, "figure_count": 0,
                               "note": "no source documents found in the input"})
            steps.append({"script": "source_index.py", "returncode": 0,
                          "stdout": "no source documents; wrote empty index",
                          "stderr": ""})

    # 4. plan
    plan_path = Path(args.plan) if args.plan else (work / "plan.json")
    if args.plan and Path(args.plan).exists():
        dk.jdump(work / "plan.used.json", dk.jload(args.plan))
    elif plan_path.exists() and not args.plan:
        pass
    elif starting:
        steps.append(call("deck_to_plan.py",
                          ["--deck", starting, "--out", plan_path,
                           "--images-dir", work / "deck_images",
                           "--case-id", case_id]))
    else:
        # No authored plan and no starting deck: write an extractive, source-located
        # draft so the pipeline always yields a deck. The agent can then edit
        # plan.json and re-run; auto_plan never invents text.
        steps.append(call("auto_plan.py",
                          ["--input", args.input, "--inputs", work / "inputs.json",
                           "--source-index", si_path, "--out", plan_path,
                           "--case-id", case_id]))
        if plan_path.exists():
            warnings.append("no authored plan: built from auto_plan.py extractive "
                            "draft; review claims and figures against the source")
        else:
            result = {"case_id": case_id, "status": "failed", "summary":
                      "No content plan and auto_plan produced none. Author "
                      "work/plan.json from the indexed source "
                      "(see references/content-plan.md) or pass --plan.",
                      "steps": steps, "warnings": warnings,
                      "source_index": str(si_path)}
            dk.jdump(out / "result.json", result)
            print("failed: no plan (see references/content-plan.md)", file=sys.stderr)
            sys.exit(1)

    # 4b. resolve figure/image paths relative to the input directory (case
    #     materials often reference "figures/fig1.png"); record any rewrite.
    path_resolutions = []
    plan_obj = dk.jload(plan_path, None)
    if isinstance(plan_obj, dict):
        for si, s in enumerate(plan_obj.get("slides", []), start=1):
            figs = []
            if isinstance(s.get("figure"), dict):
                figs.append(s["figure"])
            for im in s.get("images") or []:
                if isinstance(im, dict):
                    figs.append(im)
            for fig in figs:
                pth = fig.get("path")
                if not pth:
                    continue
                pp = Path(pth)
                if pp.exists():
                    if not pp.is_absolute():
                        fig["path"] = str(pp.resolve())
                        path_resolutions.append({"slide": si, "from": pth,
                                                 "to": fig["path"]})
                    continue
                cand = Path(args.input) / pth
                if cand.exists():
                    fig["path"] = str(cand.resolve())
                    path_resolutions.append({"slide": si, "from": pth,
                                             "to": fig["path"]})
                else:
                    path_resolutions.append({"slide": si, "from": pth,
                                             "to": None,
                                             "status": "not_found"})
        if path_resolutions:
            resolved_plan = work / "plan.resolved.json"
            dk.jdump(resolved_plan, plan_obj)
            plan_path = resolved_plan

    # 5. build
    build = call("build_deck.py",
                 ["--template", template, "--plan", plan_path,
                  "--output", out / "deck.pptx", "--work", work,
                  "--manifest", work / "slide_manifest.json",
                  "--log", work / "build_log.json"])
    steps.append(build)
    deck_exists = (out / "deck.pptx").exists()

    # 6. render
    render_ok = False
    if deck_exists and not args.skip_render:
        render = call("render_export.py",
                      ["--pptx", out / "deck.pptx", "--outdir", out,
                       "--work", work, "--plan", plan_path,
                       "--manifest", work / "slide_manifest.json",
                       "--out", work / "render_report.json"])
        steps.append(render)
        render_ok = render["returncode"] == 0
    else:
        steps.append({"script": "render_export.py", "returncode": 124,
                      "stdout": "", "stderr": "skipped"})
        warnings.append("export rendering skipped; PPTX is not export-verified")

    # 7. audit
    if deck_exists:
        audit = call("audit_deck.py",
                     ["--pptx", out / "deck.pptx", "--template", template,
                      "--plan", plan_path, "--manifest", work / "slide_manifest.json",
                      "--build-log", work / "build_log.json",
                      "--source-index", si_path,
                      "--render-report", work / "render_report.json",
                      "--out", work / "audit.json", "--md-out", work / "audit.md",
                      "--work", work])
    else:
        audit = {"script": "audit_deck.py", "returncode": 1,
                 "stdout": "", "stderr": "skipped: deck.pptx missing"}
    steps.append(audit)
    audit_obj = dk.jload(work / "audit.json", {}) or {}

    # 8. evidence map
    if not (work / "slide_manifest.json").exists():
        dk.jdump(work / "slide_manifest.json", {"slides": [], "slide_count": 0})
    steps.append(call("make_evidence.py",
                      ["--plan", plan_path, "--manifest", work / "slide_manifest.json",
                       "--source-index", si_path, "--audit", work / "audit.json",
                       "--out", work / "evidence_map.json",
                       "--md-out", work / "evidence_map.md"]))

    # 9. copy evidence/version artifacts next to the deck
    for name in ("evidence_map.json", "evidence_map.md", "audit.json", "audit.md",
                 "build_log.json", "slide_manifest.json", "render_report.json",
                 "source_index.json", "source_text.md", "template_profile.json",
                 "template_profile.md", "inputs.json"):
        srcf = work / name
        if srcf.exists():
            (out / name).write_bytes(srcf.read_bytes())
    if plan_path.exists():
        (out / "plan.json").write_bytes(plan_path.read_bytes())
    import shutil as _shutil
    for sub in ("figures", "deck_images"):
        srcd = work / sub
        if srcd.exists() and any(srcd.iterdir()):
            dstd = out / sub
            if dstd.exists():
                _shutil.rmtree(dstd)
            _shutil.copytree(srcd, dstd)

    # 10. assemble result
    manifest = dk.jload(work / "slide_manifest.json", {}) or {}
    build_log = dk.jload(work / "build_log.json", {}) or {}
    render = dk.jload(work / "render_report.json", {}) or {}
    evidence = dk.jload(work / "evidence_map.json", {}) or {}
    gates = audit_obj.get("gates", {})
    fail_gates = [k for k, v in gates.items() if v.get("status") == "fail"]
    warn_gates = [k for k, v in gates.items() if v.get("status") == "warn"]
    status = "success"
    if not deck_exists:
        status = "failed"
    elif fail_gates or render.get("status") == "failed":
        status = "partial"
    elif warn_gates or warnings or (audit_obj.get("counts", {}).get("warnings", 0) > 0):
        status = "partial"
    deck_info = {"slide_count": manifest.get("slide_count"),
                 "slides": [{"index": s.get("slide_index"), "title": s.get("title"),
                             "role": s.get("role"), "layout": s.get("layout")}
                            for s in manifest.get("slides", [])],
                 "layouts_used": sorted({s.get("layout") for s in manifest.get("slides", [])}),
                 "continuation_slides": build_log.get("continuation_slides", 0)}
    artifacts = []
    for p in sorted(out.rglob("*")):
        if p.is_file() and p.name != "result.json":
            artifacts.append({"path": str(p.relative_to(out)),
                              "bytes": p.stat().st_size,
                              "sha256": dk.sha256_file(p)})
    result = {
        "case_id": case_id,
        "status": status,
        "summary": (f"{deck_info['slide_count']} slides built from "
                    f"{len(manifest.get('slides', []))} plan slides; "
                    f"audit {audit_obj.get('status', 'not_run')}; "
                    f"export {render.get('status', 'not_run')}."),
        "inputs": {"input_dir": args.input, "template": template,
                   "starting_deck": starting, "sources": sources,
                   "case_json": inputs.get("case_json")},
        "outputs": {"pptx": str(out / "deck.pptx"),
                    "pdf": render.get("pdf"),
                    "previews_dir": render.get("previews_dir"),
                    "evidence_map_json": str(out / "evidence_map.json"),
                    "evidence_map_md": str(out / "evidence_map.md"),
                    "audit_json": str(out / "audit.json"),
                    "build_log": str(out / "build_log.json"),
                    "render_report": str(out / "render_report.json"),
                    "source_index": str(out / "source_index.json"),
                    "template_profile": str(out / "template_profile.json"),
                    "result_json": str(out / "result.json")},
        "deck": deck_info,
        "checks": {"gates": gates, "audit_status": audit_obj.get("status"),
                   "errors": audit_obj.get("counts", {}).get("errors"),
                   "warnings": audit_obj.get("counts", {}).get("warnings"),
                   "render_status": render.get("status"),
                   "render_pages": render.get("page_count"),
                   "font_substitutions": render.get("substitutions", [])},
        "evidence": {"slide_count": evidence.get("slide_count"),
                     "unresolved_locators": evidence.get("unresolved_locators"),
                     "status": evidence.get("evidence_status")},
        "sources": [{"path": p, "sha256": dk.sha256_file(p)}
                    for p in sources if Path(p).exists()],
        "uncertainties": list(dict.fromkeys(
            (inputs.get("warnings") or []) + warnings +
            [s.get("message") for s in build_log.get("warnings", [])][:20] +
            [f"{f['area']}: {f['message']}" for f in audit_obj.get("findings", [])
             if f.get("severity") in ("error", "warn")][:30])),
        "changes": {"plan_path_resolutions": path_resolutions,
                    "build_decisions": build_log.get("decisions", []),
                    "removed_template_slides": build_log.get("removed_template_slides"),
                    "theme_unchanged": build_log.get("theme_unchanged")},
        "artifacts": artifacts,
        "steps": [{"script": s.get("script"), "returncode": s.get("returncode"),
                   "stderr_tail": (s.get("stderr") or "")[-800:]} for s in steps],
        "limitations": [],
    }
    if not render_ok:
        result["limitations"].append("PPTX not export-verified in this environment")
    if not evidence.get("source_index_used"):
        result["limitations"].append("no source index: evidence locators unverified")
    contract = (inputs.get("case_json") or {}).get("output_contract")
    if contract is not None:
        result["output_contract_source"] = contract
        if isinstance(contract, dict):
            for k, v in contract.items():
                result.setdefault(k, v)
        elif isinstance(contract, list):
            # materialise every requested field name, even when this Skill has
            # no matching value: an explicit null is honest, a missing key is not.
            for k in contract:
                if isinstance(k, str) and k not in result:
                    result[k] = None
            result["output_contract_fields"] = [k for k in contract if isinstance(k, str)]
    dk.jdump(out / "result.json", result)
    print(f"status={status} slides={deck_info['slide_count']} "
          f"audit={audit_obj.get('status')} render={render.get('status')} -> "
          f"{out / 'result.json'}")
    if status == "failed":
        sys.exit(1)


if __name__ == "__main__":
    main()
