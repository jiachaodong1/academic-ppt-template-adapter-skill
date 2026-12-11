#!/usr/bin/env python3
"""Index source papers: page-located text, figure/table captions, figure crops.

PDFs are read with PyMuPDF; .md/.txt/.tex/.docx are read directly. Every page
keeps a page number so slide evidence can cite an exact locator. Figure crops
are derived from the actual PDF layout (bitmap bbox or vector drawing bbox),
never invented.

Usage:
  python3 source_index.py --input /input --out work/source_index.json \
      --text-out work/source_text.md --figures-dir work/figures
"""
from __future__ import annotations

import argparse
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

CAPTION_RE = re.compile(
    r"^\s*(?P<kind>Figure|Fig\.?|Table|图|表)\s*(?P<num>[0-9]+[A-Za-z]?)"
    r"(?:\s*[.:：、]|\s*$)",
    re.IGNORECASE)
TEXT_EXT = {".pdf", ".md", ".markdown", ".txt", ".tex", ".csv", ".docx", ".json"}


def normalize(text):
    return re.sub(r"\s+", " ", text or "").strip()


def collect_sources(input_dir, explicit):
    paths = []
    if explicit:
        paths = [Path(p) for p in explicit]
    else:
        root = Path(input_dir)
        for p in sorted(root.rglob("*")):
            if p.is_file() and p.suffix.lower() in TEXT_EXT and p.stat().st_size < 80 * 1024 * 1024:
                paths.append(p)
    # skip obvious generated outputs
    skip = ("/app/output", "/app/work", "source_index", "solution", "answer")
    out = []
    for p in paths:
        s = str(p).lower()
        if any(k in s for k in skip):
            continue
        if p.name.lower() in ("task.md", "case.json", "readme.md", "instructions.md"):
            continue
        out.append(p)
    return out


def pdf_index(path, figures_dir=None):
    try:
        import pymupdf as fitz
    except Exception as e:
        return {"path": str(path), "type": "pdf", "error": f"PyMuPDF unavailable: {e}"}
    doc = fitz.open(str(path))
    rec = {"path": str(path), "type": "pdf", "sha256": dk.sha256_file(path),
           "page_count": len(doc), "metadata": dict(doc.metadata or {}),
           "pages": [], "captions": [], "figures": []}
    full_pages = []
    for pno in range(len(doc)):
        page = doc[pno]
        w, h = page.rect.width, page.rect.height
        text = page.get_text("text")
        blocks = []
        for b in page.get_text("blocks"):
            x0, y0, x1, y1, btext, bno, btype = b[:7]
            blocks.append({"bbox": [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)],
                           "type": "image" if btype == 1 else "text",
                           "text": btext})
        rec["pages"].append({"page": pno + 1, "width_pt": round(w, 1),
                             "height_pt": round(h, 1), "text": text,
                             "blocks": blocks})
        full_pages.append(f"\n\n<!-- page {pno + 1} -->\n\n{text}")

        # captions: a text block whose first line starts with Figure/Table/图/表
        for b in blocks:
            if b["type"] != "text":
                continue
            lines = [ln.strip() for ln in b["text"].splitlines() if ln.strip()]
            if not lines:
                continue
            m = CAPTION_RE.match(lines[0])
            if not m:
                continue
            kind_raw = m.group("kind").lower().rstrip(".")
            kind = "figure" if kind_raw in ("figure", "fig", "图") else "table"
            number = f"{'Figure' if kind == 'figure' else 'Table'} {m.group('num')}"
            cap = {"page": pno + 1, "kind": kind, "number": number,
                   "bbox": b["bbox"], "text": normalize(b["text"]),
                   "raw": b["text"].strip(), "method": "text_block",
                   "confidence": "high"}
            rec["captions"].append(cap)
            if kind == "figure" and figures_dir:
                crop = extract_figure_crop(page, b["bbox"], figures_dir,
                                           pno + 1, number)
                if crop:
                    crop.update({"page": pno + 1, "number": number,
                                 "caption": normalize(b["text"]),
                                 "caption_bbox": b["bbox"]})
                    rec["figures"].append(crop)
    rec["full_text"] = "\n".join(full_pages)
    doc.close()
    return rec


def _column_range(caption_bbox, page_w):
    x0, _y0, x1, _y1 = caption_bbox
    mid = page_w / 2.0
    if x1 <= mid + 10:
        return 0, mid + 20, "left"
    if x0 >= mid - 10:
        return mid - 20, page_w, "right"
    return 0, page_w, "full"


def extract_figure_crop(page, caption_bbox, figures_dir, pno, number):
    """Crop the region above a caption that actually contains the figure.

    Bitmap bboxes are preferred (high confidence). If the figure is vector,
    drawing bboxes are unioned within the caption column (medium confidence).
    """
    try:
        figures_dir = Path(figures_dir)
        figures_dir.mkdir(parents=True, exist_ok=True)
        page_w, page_h = page.rect.width, page.rect.height
        cx0, cy0, cx1, cy1 = caption_bbox
        col_x0, col_x1, col_name = _column_range(caption_bbox, page_w)
        cap_top = cy0

        img_rects = []
        try:
            for info in page.get_image_info():
                x0, y0, x1, y1 = info["bbox"]
                if y1 <= cap_top + 4 and x0 < col_x1 and x1 > col_x0 and (x1 - x0) > 20 and (y1 - y0) > 20:
                    img_rects.append((x0, y0, x1, y1))
        except Exception:
            pass
        method = "image_bbox"
        confidence = "high"
        rects = img_rects
        if not rects:
            method = "vector_drawings_bbox"
            confidence = "medium"
            for d in page.get_drawings():
                r = d.get("rect")
                if r is None:
                    continue
                x0, y0, x1, y1 = r
                if y1 <= cap_top + 4 and x0 < col_x1 and x1 > col_x0 and (x1 - x0) > 30 and (y1 - y0) > 20:
                    # ignore page-wide rules/backgrounds
                    if (x1 - x0) > page_w * 0.95 and (y1 - y0) > page_h * 0.9:
                        continue
                    rects.append((x0, y0, x1, y1))
        if not rects:
            return None
        # keep only the contiguous cluster closest to the caption
        rects.sort(key=lambda r: r[3], reverse=True)
        anchor = rects[0]
        cluster = [anchor]
        changed = True
        while changed:
            changed = False
            ux0 = min(r[0] for r in cluster); uy0 = min(r[1] for r in cluster)
            ux1 = max(r[2] for r in cluster); uy1 = max(r[3] for r in cluster)
            for r in rects:
                if r in cluster:
                    continue
                if r[0] < ux1 + 30 and r[2] > ux0 - 30 and r[1] < uy1 + 30 and r[3] > uy0 - 30:
                    cluster.append(r)
                    changed = True
        x0 = max(0, min(r[0] for r in cluster) - 4)
        y0 = max(0, min(r[1] for r in cluster) - 4)
        x1 = min(page_w, max(r[2] for r in cluster) + 4)
        y1 = min(page_h, max(r[3] for r in cluster) + 4)
        if x1 - x0 < 40 or y1 - y0 < 30:
            return None
        # avoid clipping text: if caption is inside the crop, keep above it
        if y1 > caption_bbox[1]:
            y1 = caption_bbox[1] - 2
        clip = fitz_rect(x0, y0, x1, y1)
        pix = page.get_pixmap(clip=clip, dpi=300, alpha=False)
        num = re.sub(r"[^0-9A-Za-z]+", "", number)
        out = figures_dir / f"p{pno}_{num}.png"
        pix.save(str(out))
        return {"path": str(out), "bbox": [round(v, 1) for v in (x0, y0, x1, y1)],
                "px": [pix.width, pix.height], "method": method,
                "confidence": confidence, "column": col_name}
    except Exception as e:
        return {"error": str(e)}


def fitz_rect(x0, y0, x1, y1):
    import pymupdf as fitz
    return fitz.Rect(x0, y0, x1, y1)


def text_index(path):
    ext = path.suffix.lower()
    if ext == ".docx":
        try:
            with zipfile.ZipFile(path) as z:
                xml = z.read("word/document.xml").decode("utf-8", "ignore")
            text = re.sub(r"</w:p>", "\n", xml)
            text = re.sub(r"<[^>]+>", "", text)
            return {"path": str(path), "type": "docx", "sha256": dk.sha256_file(path),
                    "page_count": 1, "pages": [{"page": 1, "text": text,
                                                "blocks": [], "width_pt": None,
                                                "height_pt": None}],
                    "captions": [], "figures": [], "full_text": text}
        except Exception as e:
            return {"path": str(path), "type": "docx", "error": str(e)}
    try:
        text = path.read_text(encoding="utf-8", errors="ignore")
    except Exception as e:
        return {"path": str(path), "type": ext.lstrip("."), "error": str(e)}
    return {"path": str(path), "type": ext.lstrip("."), "sha256": dk.sha256_file(path),
            "page_count": 1,
            "pages": [{"page": 1, "text": text, "blocks": [], "width_pt": None,
                       "height_pt": None}],
            "captions": [], "figures": [], "full_text": text}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--sources", nargs="*", default=None)
    ap.add_argument("--out", default="work/source_index.json")
    ap.add_argument("--text-out", default=None)
    ap.add_argument("--figures-dir", default=None)
    ap.add_argument("--case-id", default=None)
    args = ap.parse_args()
    paths = collect_sources(args.input, args.sources)
    srcs = []
    for p in paths:
        p = Path(p)
        if p.suffix.lower() == ".pdf":
            rec = pdf_index(p, args.figures_dir)
        else:
            rec = text_index(p)
        srcs.append(rec)
        print(f"indexed {p} ({rec.get('page_count', '?')} pages, "
              f"{len(rec.get('captions', []))} captions)")
    out = {"case_id": args.case_id, "generated_utc": dk.now_iso(),
           "sources": srcs,
           "caption_count": sum(len(s.get("captions", [])) for s in srcs),
           "figure_count": sum(len(s.get("figures", [])) for s in srcs)}
    dk.jdump(args.out, out)
    if args.text_out:
        chunks = []
        for s in srcs:
            chunks.append(f"# Source: {s.get('path')}\n")
            for pg in s.get("pages", []):
                chunks.append(f"\n## Page {pg.get('page')}\n\n{pg.get('text','')}\n")
        Path(args.text_out).parent.mkdir(parents=True, exist_ok=True)
        Path(args.text_out).write_text("\n".join(chunks), encoding="utf-8")
    print(f"wrote {args.out}")


if __name__ == "__main__":
    main()
