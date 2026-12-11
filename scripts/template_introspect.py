#!/usr/bin/env python3
"""Dump the real structure of a .pptx template: masters, layouts, placeholders,
theme fonts/colors, contrast and layout recommendations per slide role.

Usage: python3 template_introspect.py --template t.pptx --out work/template_profile.json
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

ROLES = ["title", "section", "bullets", "two_col", "figure", "table",
         "conclusion", "references"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True)
    ap.add_argument("--out", default="work/template_profile.json")
    ap.add_argument("--md-out", default=None)
    args = ap.parse_args()
    prs = dk.Presentation(args.template)
    themes = dk.all_theme_hashes(prs)
    layouts = dk.strip_layout_objs(dk.all_layouts(prs))
    theme = dk.theme_info(prs, 0)
    colors = theme.get("colors", {})
    bg = colors.get("lt1") or "#FFFFFF"
    contrast = {k: dk.contrast_ratio(v, bg) for k, v in colors.items() if v}
    # layout recommendation per role (without a specific title, so explicit hints
    # are always validated again at build time against the actual title length)
    recommendations = {}
    for role in ROLES:
        info, method, notes = dk.choose_layout(prs, role)
        recommendations[role] = {"layout": info["name"], "method": method,
                                 "notes": notes, "xml_type": info["xml_type"]}
    # font availability
    import shutil
    fc = shutil.which("fc-match")
    font_availability = {}
    if fc:
        for key in ("major", "minor"):
            fam = theme.get("fonts", {}).get(key, {}).get("latin") or ""
            if fam:
                r = dk.run([fc, "-f", "%{family}|%{file}", fam], timeout=20)
                matched, _, path = (r.get("stdout") or "").partition("|")
                font_availability[f"{key}_latin"] = {
                    "requested": fam, "matched": matched.strip(),
                    "exact": fam.lower() in matched.lower(), "file": path.strip()}
    out = {"generated_utc": dk.now_iso(), "path": str(args.template),
           "sha256": dk.sha256_file(args.template),
           "slide_size_in": [round(prs.slide_width / dk.EMU_IN, 3),
                             round(prs.slide_height / dk.EMU_IN, 3)],
           "masters": len(prs.slide_masters), "layouts": layouts,
           "themes": themes, "theme": theme,
           "contrast_on_background": contrast,
           "font_availability": font_availability,
           "recommended_layouts": recommendations,
           "capability_summary": {
               "n_layouts": len(layouts),
               "n_with_title": sum(1 for l in layouts if l["n_title"]),
               "n_with_picture": sum(1 for l in layouts if l["n_picture"]),
               "n_two_column": sum(1 for l in layouts if l["n_content"] >= 2),
               "n_vertical": sum(1 for l in layouts if l["is_vertical"]),
               "n_blank": sum(1 for l in layouts if l["xml_type"] == "blank")},
           "uncertainties": [
               "Placeholder geometry is read from the layout; if a layout has no "
               "explicit transform the master/default is used.",
               "Theme font availability is checked with fc-match; the export may "
               "still substitute if LibreOffice cannot load the file."]}
    dk.jdump(args.out, out)
    if args.md_out:
        lines = [f"# Template profile — {Path(args.template).name}", "",
                 f"- slide size: {out['slide_size_in'][0]} × {out['slide_size_in'][1]} in",
                 f"- masters: {len(prs.slide_masters)} · layouts: {len(layouts)}",
                 f"- theme major font: {theme.get('fonts', {}).get('major', {}).get('latin')}",
                 f"- theme minor font: {theme.get('fonts', {}).get('minor', {}).get('latin')}",
                 f"- theme accent1: {colors.get('accent1')}", "",
                 "## Layouts", "",
                 "| # | name | type | title | content | picture | title box (in) |",
                 "|-|-|-|-|-|-|-|"]
        for i, l in enumerate(layouts):
            tr = l.get("title_rect")
            trs = f"{tr[0]:.2f},{tr[1]:.2f},{tr[2]:.2f},{tr[3]:.2f}" if tr else "—"
            lines.append(f"| {i} | {l['name']} | {l['xml_type']} | {l['n_title']} | "
                         f"{l['n_content']} | {l['n_picture']} | {trs} |")
        lines += ["", "## Recommended layout per role", ""]
        for role, rec in recommendations.items():
            lines.append(f"- **{role}**: {rec['layout']} ({rec['method']})")
        Path(args.md_out).parent.mkdir(parents=True, exist_ok=True)
        Path(args.md_out).write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"template profile: {len(layouts)} layouts, {len(prs.slide_masters)} master(s) "
          f"-> {args.out}")


if __name__ == "__main__":
    main()
