#!/usr/bin/env python3
"""Discover and classify the actual case inputs (never trust file labels).

Scans the input directory, reads case.json/task.md when present, opens every .pptx
to count slides/layouts, and classifies template vs starting deck from evidence.

Usage: python3 discover_inputs.py --input /input --out work/inputs.json
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

DECK_EXT = {".pptx", ".potx", ".ppt"}
PDF_EXT = {".pdf"}
IMG_EXT = {".png", ".jpg", ".jpeg", ".svg", ".gif", ".bmp", ".tif", ".tiff"}
TEXT_EXT = {".md", ".txt", ".tex", ".csv", ".json", ".docx"}


def deck_facts(path):
    try:
        prs = dk.Presentation(path)
    except Exception as e:
        return {"path": str(path), "error": f"cannot open: {e}"}
    layouts = sum(len(m.slide_layouts) for m in prs.slide_masters)
    texts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                t = shape.text_frame.text.strip()
                if t:
                    texts.append(t)
    chars = sum(len(t) for t in texts)
    return {"path": str(path), "sha256": dk.sha256_file(path),
            "slides": len(prs.slides), "masters": len(prs.slide_masters),
            "layouts": layouts,
            "slide_size_in": [round(prs.slide_width / dk.EMU_IN, 3),
                              round(prs.slide_height / dk.EMU_IN, 3)],
            "text_chars": chars, "avg_chars_per_slide": round(chars / max(1, len(prs.slides)), 1),
            "layout_names": [l.name for m in prs.slide_masters for l in m.slide_layouts]}


def classify_decks(decks):
    usable = [d for d in decks if "error" not in d]
    for d in usable:
        sparse = d["slides"] == 0 or d["avg_chars_per_slide"] < 25
        d["looks_like_template"] = bool(d["layouts"] >= 4 and sparse)
        d["looks_like_content"] = d["slides"] > 0 and not sparse
    templates = [d for d in usable if d["looks_like_template"]]
    content = [d for d in usable if d["looks_like_content"]]
    template = max(templates, key=lambda d: d["layouts"]) if templates else None
    starting = None
    remaining = [d for d in content if not template or d["path"] != template["path"]]
    if remaining:
        starting = max(remaining, key=lambda d: d["slides"])
    return template, starting, usable


def find_case_refs(obj, base):
    refs = []
    if isinstance(obj, dict):
        for v in obj.values():
            refs.extend(find_case_refs(v, base))
    elif isinstance(obj, list):
        for v in obj:
            refs.extend(find_case_refs(v, base))
    elif isinstance(obj, str):
        low = obj.lower()
        if any(low.endswith(ext) for ext in (".pptx", ".potx", ".pdf", ".md", ".txt", ".docx")):
            p = Path(obj)
            if not p.is_absolute():
                p = base / obj
            refs.append(str(p))
    return refs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--out", default="work/inputs.json")
    ap.add_argument("--case-id", default=None)
    args = ap.parse_args()
    root = Path(args.input)
    files = []
    decks, pdfs, images, texts = [], [], [], []
    case_json = None
    task_md = None
    if root.exists():
        for p in sorted(root.rglob("*")):
            if not p.is_file():
                continue
            rel = str(p.relative_to(root))
            ext = p.suffix.lower()
            rec = {"path": str(p), "rel": rel, "size": p.stat().st_size,
                   "kind": ("deck" if ext in DECK_EXT else "pdf" if ext in PDF_EXT else
                            "image" if ext in IMG_EXT else
                            "text" if ext in TEXT_EXT else "other")}
            files.append(rec)
            if ext in DECK_EXT:
                decks.append(deck_facts(p))
            elif ext in PDF_EXT:
                pdfs.append(rec)
            elif ext in IMG_EXT:
                images.append(rec)
            elif ext in TEXT_EXT:
                texts.append(rec)
            if p.name.lower() == "case.json":
                try:
                    case_json = json.loads(p.read_text(encoding="utf-8"))
                except Exception as e:
                    case_json = {"_parse_error": str(e), "_path": str(p)}
            if p.name.lower() == "task.md":
                try:
                    task_md = {"path": str(p), "text": p.read_text(encoding="utf-8")[:20000]}
                except Exception:
                    pass
    template, starting, usable = classify_decks(decks)
    # case.json explicit refs override the heuristic
    refs = find_case_refs(case_json, root) if case_json else []
    warnings = []
    explicit_template = explicit_starting = None
    for ref in refs:
        low = ref.lower()
        if low.endswith((".pptx", ".potx")):
            facts = next((d for d in usable if d["path"] == ref), None)
            if facts and facts.get("slides", 0) <= 1:
                explicit_template = facts
            elif facts:
                # a deck named template-ish is treated as template only if empty
                if any(k in Path(ref).stem.lower() for k in ("template", "master", "模板", "母版")):
                    explicit_template = facts
                else:
                    explicit_starting = facts
    if explicit_template:
        template = explicit_template
    if explicit_starting:
        starting = explicit_starting
    if template and starting and template["path"] == starting["path"]:
        starting = None
    if len(pdfs) == 0 and len([t for t in texts if Path(t["path"]).suffix.lower() != ".json"]) == 0:
        warnings.append("no paper/source document found; a plan must carry its own evidence")
    if template is None:
        warnings.append("no template-like .pptx identified; pass --template explicitly")
    out = {"case_id": args.case_id, "generated_utc": dk.now_iso(),
           "input_dir": str(root), "files": files,
           "decks": usable, "template": template, "starting_deck": starting,
           "pdfs": pdfs, "images": images, "texts": texts,
           "case_json": case_json, "task_md": task_md,
           "case_refs": refs, "warnings": warnings,
           "classification_notes": [
               "template-like = >=4 layouts and (0 slides or <25 text chars/slide)",
               "starting deck = has slides with content",
               "when two decks exist, the one with more layouts and less text is the template"]}
    dk.jdump(args.out, out)
    print(f"inputs: {len(files)} files, decks={len(usable)}, pdfs={len(pdfs)}, "
          f"template={template['path'] if template else None}, "
          f"starting_deck={starting['path'] if starting else None}")
    for w in warnings:
        print("[warn]", w, file=sys.stderr)


if __name__ == "__main__":
    main()
