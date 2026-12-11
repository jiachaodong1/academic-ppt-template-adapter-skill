#!/usr/bin/env python3
"""Export the deck to PDF with LibreOffice and verify the rendering.

Verification is independent of the builder: page count, page geometry, fonts used,
text presence per slide, picture presence, text inside the page, and effective
figure resolution. PNG previews are written for human inspection. If LibreOffice
is unavailable, the failure is recorded honestly; the PPTX is never silently
declared rendered.

Usage:
  python3 render_export.py --pptx out.pptx --outdir out --work work \
      --plan plan.json --manifest work/slide_manifest.json --out work/render_report.json
"""
from __future__ import annotations

import argparse
import os
import re
import shlex
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

SUBSET_RE = re.compile(r"^[A-Z]{6}\+")


def norm_text(s):
    s = str(s or "")
    s = s.replace("–", "-").replace("—", "-").replace("−", "-")
    s = s.replace("ﬁ", "fi").replace("ﬂ", "fl").replace(" ", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip().lower()


def strip_subset(name):
    return SUBSET_RE.sub("", name or "")


def fam_key(name):
    return re.sub(r"[^a-z0-9]", "", (name or "").lower())


def resolve_soffice(explicit=None):
    if explicit:
        return shlex.split(explicit), "explicit"
    env = os.environ.get("PPTX_SOFFICE")
    if env:
        return shlex.split(env), "env:PPTX_SOFFICE"
    for name in ("soffice", "libreoffice", "loimpress"):
        path = shutil.which(name)
        if path:
            return [path], "PATH:" + name
    return None, "not_found"


def convert(pptx, outdir, work, explicit=None):
    cmd, source = resolve_soffice(explicit)
    if cmd is None:
        return {"ok": False, "reason": "LibreOffice/soffice not found",
                "source": source, "logs": []}
    profile = Path(work).resolve() / "lo_profile_render"
    profile.mkdir(parents=True, exist_ok=True)
    logs = []
    candidates = [cmd]
    if source != "explicit" and cmd[0] != "/usr/bin/libreoffice":
        lo = shutil.which("libreoffice")
        if lo:
            candidates.append([lo])
    for candidate in candidates:
        full = list(candidate) + [
            f"-env:UserInstallation=file://{profile}",
            "--headless", "--norestore",
            "--convert-to", "pdf",
            "--outdir", str(outdir), str(pptx)]
        rec = dk.run(full, timeout=300,
                     env={**os.environ, "HOME": str(Path(work).resolve())})
        rec["resolved_command"] = candidate
        logs.append(rec)
        pdf = Path(outdir) / (Path(pptx).stem + ".pdf")
        if rec["returncode"] == 0 and pdf.exists() and pdf.stat().st_size > 1000:
            return {"ok": True, "pdf": str(pdf), "command": full, "source": source,
                    "logs": logs}
    return {"ok": False, "reason": "conversion failed", "source": source, "logs": logs}


def pptx_expectations(pptx_path):
    """Text chunks and picture counts per slide, read from the actual PPTX."""
    prs = dk.Presentation(pptx_path)
    slides = []
    for idx, slide in enumerate(prs.slides, start=1):
        texts, pics = [], []
        for shape in slide.shapes:
            if shape.is_placeholder:
                try:
                    if shape.placeholder_format.idx in (10, 11, 12) or \
                            dk.ph_type_name(shape) in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"):
                        continue
                except Exception:
                    pass
            if shape.has_text_frame and shape.text_frame.text.strip():
                for p in shape.text_frame.paragraphs:
                    if p.text.strip():
                        texts.append(p.text.strip())
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            texts.append(cell.text.strip())
            try:
                if hasattr(shape, "image"):
                    pics.append({"name": shape.name, "px": list(shape.image.size)})
            except Exception:
                pass
        slides.append({"slide": idx, "texts": texts, "pictures": pics,
                       "notes": slide.notes_slide.notes_text_frame.text
                       if slide.has_notes_slide else ""})
    return slides


def page_text_norm(page):
    return norm_text(page.get_text("text"))


def find_bbox(page, text):
    probe = text if len(text) <= 80 else text[:60]
    try:
        rects = page.search_for(probe)
        if not rects and len(text) > 30:
            rects = page.search_for(text[:30])
        return rects[0] if rects else None
    except Exception:
        return None


def verify(pptx_path, pdf_path, plan, manifest, outdir, dpi):
    import pymupdf as fitz
    prs = dk.Presentation(pptx_path)
    doc = fitz.open(pdf_path)
    expected_pages = len(prs.slides)
    issues = []
    per_slide = []
    info = {"pdf": pdf_path, "page_count": len(doc), "expected_pages": expected_pages,
            "page_size_pt": [round(doc[0].rect.width, 2), round(doc[0].rect.height, 2)]
            if len(doc) else None,
            "slide_size_in": [round(prs.slide_width / dk.EMU_IN, 3),
                              round(prs.slide_height / dk.EMU_IN, 3)],
            "status": "ok", "issues": issues}
    if len(doc) != expected_pages:
        issues.append({"slide": None, "severity": "error",
                       "message": f"PDF has {len(doc)} pages, deck has {expected_pages} slides"})
        info["status"] = "failed"
    if len(doc):
        ratio_pdf = doc[0].rect.width / doc[0].rect.height
        ratio_ppt = prs.slide_width / prs.slide_height
        if abs(ratio_pdf - ratio_ppt) / ratio_ppt > 0.01:
            issues.append({"slide": None, "severity": "error",
                           "message": f"PDF aspect {ratio_pdf:.4f} differs from slide aspect "
                                      f"{ratio_ppt:.4f}"})
            info["status"] = "failed"
    exp = pptx_expectations(pptx_path)
    has_cjk = any(ord(c) > 0x2E80 for s in exp for t in s["texts"] for c in t)
    preview_dir = Path(outdir) / "previews"
    preview_dir.mkdir(parents=True, exist_ok=True)
    all_fonts = set()
    substitutions = []
    for pno in range(len(doc)):
        page = doc[pno]
        ptext = page_text_norm(page)
        ptext_flat = re.sub(r"\s+", "", ptext)
        exp_slide = exp[pno] if pno < len(exp) else {"texts": [], "pictures": []}
        missing = []
        for chunk in exp_slide["texts"]:
            n = norm_text(chunk)
            if len(n) < 5:
                continue
            # CJK renders wrap between characters; compare with all whitespace removed
            if n not in ptext and re.sub(r"\s+", "", n) not in ptext_flat:
                # tolerate line-break/hyphenation extraction differences via token overlap
                toks = [t for t in re.findall(r"[a-z0-9%.+]+", n) if len(t) > 1]
                found = sum(1 for t in toks if t in ptext)
                overlap = found / len(toks) if toks else 0
                if overlap < 0.8:
                    missing.append({"text": chunk[:120], "token_overlap": round(overlap, 2)})
        if missing:
            issues.append({"slide": pno + 1, "severity": "error",
                           "message": f"{len(missing)} text chunk(s) missing from the PDF page",
                           "detail": missing[:6]})
            info["status"] = "failed"
        # bounds of found text
        out_of_bounds = []
        for chunk in exp_slide["texts"]:
            n = norm_text(chunk)
            if len(n) < 8:
                continue
            rect = find_bbox(page, chunk)
            if rect is None:
                continue
            if rect.x0 < 2 or rect.y0 < 2 or rect.x1 > page.rect.width - 2 \
                    or rect.y1 > page.rect.height - 2:
                out_of_bounds.append({"text": chunk[:80],
                                      "bbox": [round(v, 1) for v in rect]})
        if out_of_bounds:
            issues.append({"slide": pno + 1, "severity": "error",
                           "message": "text outside the page edge",
                           "detail": out_of_bounds[:5]})
            info["status"] = "failed"
        # pictures
        placed = []
        for im in page.get_image_info():
            x0, y0, x1, y1 = im["bbox"]
            w, h = x1 - x0, y1 - y0
            if w < 60 or h < 60 or (w * h) < 0.01 * page.rect.width * page.rect.height:
                continue
            dpi_eff = im["width"] / (w / 72.0) if w else None
            placed.append({"bbox": [round(v, 1) for v in im["bbox"]],
                           "px": [im["width"], im["height"]],
                           "effective_dpi": round(dpi_eff, 1) if dpi_eff else None})
        expected_pics = len(exp_slide["pictures"])
        if expected_pics and len(placed) < expected_pics:
            issues.append({"slide": pno + 1, "severity": "error",
                           "message": f"expected {expected_pics} picture(s), PDF page has "
                                      f"{len(placed)}", "detail": placed[:4]})
            info["status"] = "failed"
        for p in placed:
            if p["effective_dpi"] and p["effective_dpi"] < 90:
                issues.append({"slide": pno + 1, "severity": "warn",
                               "message": f"rendered figure is {p['effective_dpi']:.0f} dpi"})
        # preview
        pix = page.get_pixmap(dpi=dpi)
        out_png = preview_dir / f"slide-{pno + 1:02d}.png"
        pix.save(str(out_png))
        fonts = []
        for f in page.get_fonts(full=True):
            name = strip_subset(f[3] if len(f) > 3 else "")
            fonts.append(name)
            all_fonts.add(name)
        unresolved = [s for s in set(re.findall(r"�", page.get_text()))]
        per_slide.append({"slide": pno + 1, "chars": len(page.get_text()),
                          "text_chunks_expected": len(exp_slide["texts"]),
                          "missing_text": len(missing), "pictures": placed,
                          "fonts": sorted(set(fonts)),
                          "preview": str(out_png),
                          "replacement_chars": len(unresolved)})
    # theme font presence
    theme = dk.theme_info(prs, 0)
    theme_fonts = []
    for key in ("major", "minor"):
        f = theme.get("fonts", {}).get(key, {})
        for tag in ("latin", "ea"):
            fam = f.get(tag) or ""
            if fam and (tag != "ea" or has_cjk):
                theme_fonts.append({"role": f"{key}_{tag}", "family": fam})
    pdf_fams = {fam_key(x): x for x in all_fonts}
    missing_fonts = []
    for tf in theme_fonts:
        if fam_key(tf["family"]) in pdf_fams:
            continue
        # a theme ea font only applies to CJK text; report as substitution anyway
        candidates = [x for x in all_fonts
                      if fam_key(x) not in {fam_key(t["family"]) for t in theme_fonts}]
        missing_fonts.append({"family": tf["family"], "role": tf["role"],
                              "pdf_fonts_present": sorted(set(candidates))[:8]})
    info["fonts"] = sorted(all_fonts)
    info["theme_fonts"] = theme_fonts
    info["substitutions"] = missing_fonts
    info["previews_dir"] = str(preview_dir)
    info["issue_count"] = len(issues)
    info["per_slide"] = per_slide
    doc.close()
    return info


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--work", default="work")
    ap.add_argument("--plan", default=None)
    ap.add_argument("--manifest", default=None)
    ap.add_argument("--out", default="work/render_report.json")
    ap.add_argument("--soffice", default=None)
    ap.add_argument("--dpi", type=int, default=110)
    args = ap.parse_args()
    outdir = Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    Path(args.work).mkdir(parents=True, exist_ok=True)
    plan = dk.jload(args.plan, {}) or {}
    manifest = dk.jload(args.manifest, {}) or {}
    conv = convert(args.pptx, outdir, args.work, args.soffice)
    report = {"case_id": plan.get("case_id"), "generated_utc": dk.now_iso(),
              "pptx": str(args.pptx), "soffice_source": conv.get("source"),
              "conversion": {k: v for k, v in conv.items() if k != "logs"},
              "logs": conv.get("logs", [])}
    if not conv.get("ok"):
        report.update({"status": "failed", "issues": [
            {"slide": None, "severity": "error",
             "message": conv.get("reason", "export failed")}],
            "issue_count": 1})
        dk.jdump(args.out, report)
        print(f"render failed: {conv.get('reason')} -> {args.out}", file=sys.stderr)
        sys.exit(1)
    try:
        info = verify(args.pptx, conv["pdf"], plan, manifest, outdir, args.dpi)
    except Exception as e:
        report.update({"status": "failed", "issues": [
            {"slide": None, "severity": "error", "message": f"PDF verification error: {e}"}],
            "issue_count": 1})
        dk.jdump(args.out, report)
        print(f"render verification failed: {e}", file=sys.stderr)
        sys.exit(1)
    report.update(info)
    dk.jdump(args.out, report)
    print(f"render {info['status']}: pages={info['page_count']}/{info['expected_pages']} "
          f"issues={info['issue_count']} -> {conv['pdf']}")
    if info["status"] != "ok":
        sys.exit(1)


if __name__ == "__main__":
    main()
