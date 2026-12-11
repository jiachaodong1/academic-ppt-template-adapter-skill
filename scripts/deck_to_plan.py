#!/usr/bin/env python3
"""Convert an existing starting deck into an editable content plan.

Useful when the case provides a deck that must be adapted to a new template.
Text, bullets, notes, tables and pictures are preserved; pictures are exported
to files. Evidence locators point to the original slide ("starting deck slide N").
No caption is invented: an existing caption is kept only if present.

Usage: python3 deck_to_plan.py --deck old.pptx --out plan.json --images-dir work/deck_images
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

CAP_RE = re.compile(r"^(Figure|Fig\.?|Table)\s*([0-9]+[A-Za-z]?)", re.IGNORECASE)


def role_for(slide, index, total):
    layout = slide.slide_layout
    xtype = layout._element.get("type") or ""
    if xtype == "title" or dk.title_placeholder(slide) is not None and index == 1:
        return "title"
    title = dk.title_placeholder(slide)
    ttext = title.text_frame.text.lower() if title is not None else ""
    if "reference" in ttext or "参考文献" in ttext:
        return "references"
    if xtype == "secHead":
        return "section"
    pics = [s for s in slide.shapes if hasattr(s, "image")]
    if pics:
        return "figure"
    if any(getattr(s, "has_table", False) for s in slide.shapes):
        return "table"
    bodies = [s for s in slide.placeholders
              if not dk._is_meta(s) and dk.ph_type_name(s) in dk.CONTENT_TYPES
              and s.has_text_frame and s.text_frame.text.strip()]
    if len(bodies) >= 2:
        return "two_col"
    if index == total and len(slide.shapes) and not any(
            s.has_text_frame and s.text_frame.text.strip() for s in slide.shapes if s is not title):
        return "conclusion"
    return "bullets"


def extract_table(shape):
    tbl = shape.table
    rows = []
    for row in tbl.rows:
        rows.append([cell.text.strip() for cell in row.cells])
    if not rows:
        return None
    headers = rows[0]
    body = rows[1:]
    return {"headers": headers, "rows": body,
            "caption": "", "font_pt": 12, "min_font_pt": 9}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--images-dir", default="work/deck_images")
    ap.add_argument("--case-id", default=None)
    args = ap.parse_args()
    prs = dk.Presentation(args.deck)
    imdir = Path(args.images_dir)
    imdir.mkdir(parents=True, exist_ok=True)
    slides = []
    total = len(prs.slides)
    uncertain = []
    for idx, slide in enumerate(prs.slides, start=1):
        role = role_for(slide, idx, total)
        title_ph = dk.title_placeholder(slide)
        title = title_ph.text_frame.text.strip() if title_ph is not None else ""
        body_phs = [s for s in slide.placeholders
                    if not dk._is_meta(s) and s is not title_ph and
                    dk.ph_type_name(s) in dk.CONTENT_TYPES]
        bullets = []
        subtitle = ""
        for ph in body_phs:
            if not ph.has_text_frame or not ph.text_frame.text.strip():
                continue
            if role == "title" and dk.ph_type_name(ph) == "SUBTITLE":
                subtitle = ph.text_frame.text.strip()
                continue
            for p in ph.text_frame.paragraphs:
                if p.text.strip():
                    bullets.append({"text": p.text.strip(), "level": int(p.level or 0)})
        fig = None
        images = []
        for shape in slide.shapes:
            if not hasattr(shape, "image"):
                continue
            try:
                ext = shape.image.ext
                blob = shape.image.blob
                name = f"slide{idx:02d}_{shape.name.replace(' ', '_')}.{ext}"
                path = imdir / name
                path.write_bytes(blob)
                rec = {"path": str(path), "px": list(shape.image.size)}
            except Exception as e:
                uncertain.append({"slide": idx, "issue": f"image export failed: {e}"})
                continue
            # existing caption text: nearest text starting with Figure/Table
            caption = ""
            number = "Figure"
            for tshape in slide.shapes:
                if tshape.has_text_frame:
                    tt = tshape.text_frame.text.strip()
                    m = CAP_RE.match(tt)
                    if m:
                        number = f"{'Figure' if m.group(1).lower().startswith('fig') else 'Table'} {m.group(2)}"
                        caption = re.sub(CAP_RE, "", tt).lstrip(". :：、")
                        break
            rec.update({"number": number, "caption": caption,
                        "ref": f"starting deck slide {idx}"})
            images.append(rec)
        if len(images) == 1:
            fig = images[0]
            images = []
        elif images:
            fig = None
        table = None
        for shape in slide.shapes:
            if getattr(shape, "has_table", False):
                table = extract_table(shape)
                break
        notes = ""
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        ev = [{"ref": f"starting deck slide {idx}"}]
        s = {"role": role, "title": title, "notes": notes, "evidence": ev,
             "takeaway": bullets[0]["text"] if bullets else title,
             "bullets": bullets if role not in ("two_col",) else [],
             "subtitle": subtitle}
        if role == "two_col":
            per_col = max(1, (len(bullets) + 1) // 2)
            s["columns"] = [{"bullets": bullets[:per_col]},
                            {"bullets": bullets[per_col:]}]
        if fig:
            s["figure"] = fig
        if images:
            s["images"] = images
        if table:
            s["table"] = table
        if not title:
            uncertain.append({"slide": idx, "issue": "no title detected"})
        slides.append(s)
    plan = {"case_id": args.case_id or Path(args.deck).stem,
            "title": slides[0].get("title") if slides else "",
            "meta": {"source_kind": "starting_deck",
                     "source_deck": str(args.deck),
                     "language": "unknown", "slide_count": len(slides),
                     "min_body_pt": 14, "min_title_pt": 20,
                     "continuation_suffix": " (cont.)",
                     "footer": "", "page_numbers": True,
                     "warning": "converted from a starting deck; verify numbers "
                                "and captions against the paper before presenting"},
            "slides": slides,
            "uncertainties": uncertain}
    dk.jdump(args.out, plan)
    print(f"converted {total} slides -> {args.out}; "
          f"{len(uncertain)} uncertainty item(s)")


if __name__ == "__main__":
    main()
