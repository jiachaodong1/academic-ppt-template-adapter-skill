#!/usr/bin/env python3
"""Build the per-slide evidence map by joining the plan, the deck manifest, the
source index and the audit. Every slide gets its claim, layout, locators, figure
and verification status; unresolved locators are surfaced, never hidden.

Usage: python3 make_evidence.py --plan plan.json --manifest work/slide_manifest.json \
    --source-index work/source_index.json --audit work/audit.json \
    --out work/evidence_map.json --md-out work/evidence_map.md
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

PAGE_RE = re.compile(r"\b(?:p\.?|page)\s*(\d+)\b", re.IGNORECASE)


def norm(s):
    s = str(s or "").replace("–", "-").replace("—", "-")
    return re.sub(r"\s+", " ", s).strip().lower()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--manifest", required=True)
    ap.add_argument("--source-index", default=None)
    ap.add_argument("--audit", default=None)
    ap.add_argument("--out", required=True)
    ap.add_argument("--md-out", default=None)
    args = ap.parse_args()
    plan = dk.jload(args.plan, {}) or {}
    manifest = dk.jload(args.manifest, {}) or {}
    src = dk.jload(args.source_index, None) if args.source_index else None
    audit = dk.jload(args.audit, None) if args.audit else None
    pages = {}
    full = ""
    if src:
        srcs = src.get("sources", [])
        primary = next((x for x in srcs
                        if "paper" in Path(x.get("path", "")).name.lower()), None)
        primary = primary or (srcs[0] if srcs else {"pages": [], "full_text": ""})
        for s in srcs:
            full += "\n" + s.get("full_text", "")
        for pg in primary.get("pages", []):
            pages[int(pg.get("page", 0))] = norm(pg.get("text", ""))
    full_norm = norm(full)
    has_source = bool(full_norm)
    if not has_source:
        src = None
    slide_findings = {}
    if audit:
        for f in audit.get("findings", []):
            if f.get("slide"):
                slide_findings.setdefault(int(f["slide"]), []).append(f)
    plan_slides = plan.get("slides", [])
    records = []
    unresolved = 0
    for rec in manifest.get("slides", []):
        pi = int(rec.get("plan_index", 0))
        s = plan_slides[pi - 1] if 0 < pi <= len(plan_slides) else {}
        evs = []
        for ev in (s.get("evidence") or []):
            if isinstance(ev, str):
                ev = {"ref": ev}
            ref = str(ev.get("ref") or ev.get("source") or "")
            quote = str(ev.get("quote") or "")
            m = PAGE_RE.search(ref)
            page = int(m.group(1)) if m else None
            status = "unverified"
            if src:
                if page is not None and page not in pages:
                    status = "page_missing"
                    unresolved += 1
                elif quote and norm(quote) not in full_norm:
                    status = "quote_not_verbatim"
                    unresolved += 1
                elif page is not None and quote and norm(quote) not in pages.get(page, ""):
                    status = "quote_on_other_page"
                else:
                    status = "located"
            evs.append({"ref": ref, "quote": quote, "page": page, "status": status})
        figs = []
        for f in rec.get("figures", []):
            figs.append({"path": f.get("path"), "original": f.get("original"),
                         "display_in": f.get("display_in"),
                         "effective_dpi": f.get("effective_dpi"),
                         "aspect_native": f.get("aspect_native"),
                         "aspect_display": f.get("aspect_display"),
                         "method": f.get("method")})
        fig_spec = s.get("figure") or {}
        issues = slide_findings.get(rec.get("slide_index"), [])
        status = "verified"
        if issues:
            status = "warn" if all(i.get("severity") == "warn" for i in issues) else "error"
        if src and any(e["status"] in ("page_missing", "quote_not_verbatim") for e in evs):
            status = "warn" if status == "verified" else status
        records.append({
            "slide": rec.get("slide_index"), "plan_index": pi,
            "role": rec.get("role"), "claim": rec.get("takeaway") or rec.get("title"),
            "title": rec.get("title"), "layout": rec.get("layout"),
            "layout_method": rec.get("layout_method"),
            "continued": rec.get("continued", False),
            "evidence": evs,
            "figure": ({"number": fig_spec.get("number"),
                        "caption": fig_spec.get("caption"),
                        "ref": fig_spec.get("ref"), "rendered": figs}
                       if fig_spec else None),
            "notes": rec.get("notes", ""),
            "status": status,
            "findings": issues})
    out = {"case_id": plan.get("case_id"), "generated_utc": dk.now_iso(),
           "slide_count": len(records), "unresolved_locators": unresolved,
           "source_index_used": bool(src),
           "evidence_status": ("verified" if src and unresolved == 0 else
                               "partial" if src else "no_source_index"),
           "slides": records}
    dk.jdump(args.out, out)
    if args.md_out:
        lines = [f"# Per-slide evidence map — {out['case_id']}", "",
                 f"Slides: {len(records)} · unresolved locators: {unresolved} · "
                 f"source index: {'yes' if src else 'no'}", "",
                 "| # | Claim | Layout | Evidence (source locator) | Figure | Status |",
                 "|-|-|-|-|-|-|"]
        for r in records:
            ev = "; ".join(f"{e['ref']}" + (f" [\"{e['quote'][:60]}\"]" if e.get("quote") else "")
                           + f" ({e['status']})" for e in r["evidence"]) or "—"
            fig = "—"
            if r.get("figure"):
                f = r["figure"]
                fig = f"{f.get('number') or ''} {f.get('ref') or ''}".strip() or "image"
            claim = (r.get("claim") or r.get("title") or "").replace("|", "\\|")[:120]
            lines.append(f"| {r['slide']} | {claim} | {r.get('layout','')} | {ev[:220]} | "
                         f"{fig[:90]} | {r['status']} |")
        lines += ["", "## Notes", "",
                  "- Quotes are checked against the indexed source text; a "
                  "`quote_not_verbatim` status means the agent must fix the quote "
                  "before presenting.",
                  "- `layout_method` records whether a layout was chosen explicitly, "
                  "by signature, or with a fallback."]
        Path(args.md_out).parent.mkdir(parents=True, exist_ok=True)
        Path(args.md_out).write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"evidence map: {len(records)} slides, {unresolved} unresolved locator(s) "
          f"-> {args.out}")


if __name__ == "__main__":
    main()
