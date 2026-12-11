#!/usr/bin/env python3
"""Audit a generated deck against its template, plan, manifest and source index.

Checks are structural and deterministic: real layout/theme inheritance, placeholder
mapping, text fit/overlap, figure aspect/crop/dpi, caption numbering, batch
consistency, numeric grounding, and (when supplied) export-render results.

Usage:
  python3 audit_deck.py --pptx out.pptx --template template.pptx --plan plan.json \
      --manifest work/slide_manifest.json --source-index work/source_index.json \
      --out work/audit.json
"""
from __future__ import annotations

import argparse
import math
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

from pptx.enum.shapes import MSO_SHAPE_TYPE

NUM_RE = re.compile(r"\d[\d,]*\.?\d*%?")
PAGE_REF_RE = re.compile(r"\b(?:p\.?|page)\s*(\d+)\b", re.IGNORECASE)


def norm(text):
    if text is None:
        return ""
    t = str(text)
    t = t.replace("–", "-").replace("—", "-").replace("−", "-")
    t = t.replace(" ", " ")
    return re.sub(r"\s+", " ", t).strip().lower()


def num_tokens(text):
    out = set()
    for m in NUM_RE.findall(text or ""):
        out.add(m.replace(",", "").rstrip("."))
    return out


def all_text_of_shape(shape):
    if not shape.has_text_frame:
        return ""
    return "\n".join(p.text for p in shape.text_frame.paragraphs)


def is_meta_shape(shape):
    if not shape.is_placeholder:
        return False
    try:
        return shape.placeholder_format.idx in (10, 11, 12) or \
            dk.ph_type_name(shape) in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER")
    except Exception:
        return False


def shape_type_name(shape):
    try:
        if shape.is_placeholder:
            return "placeholder:" + dk.ph_type_name(shape)
        return str(shape.shape_type)
    except Exception:
        return "unknown"


class Auditor:
    def __init__(self, args):
        self.args = args
        self.prs = dk.Presentation(args.pptx)
        self.template = dk.Presentation(args.template)
        self.plan = dk.jload(args.plan, {}) or {}
        self.manifest = dk.jload(args.manifest, {}) or {}
        self.build_log = dk.jload(args.build_log, {}) or {}
        self.source_index = dk.jload(args.source_index, None) if args.source_index else None
        self.render = dk.jload(args.render_report, None) if args.render_report else None
        self.workdir = Path(args.work or "work")
        self.meas = dk.Measurer(self.workdir)
        self.theme = dk.theme_info(self.prs, 0)
        self.major, self.minor = self._theme_fonts(self.theme)
        self.layout_parts = {}
        for mi, master in enumerate(self.prs.slide_masters):
            for layout in master.slide_layouts:
                self.layout_parts[str(layout.part.partname)] = (mi, layout)
        self.findings = []
        self.gates = {}

    @staticmethod
    def _theme_fonts(theme):
        fonts = theme.get("fonts", {})
        return (fonts.get("major", {}).get("latin") or "DejaVu Sans",
                fonts.get("minor", {}).get("latin") or "DejaVu Sans")

    def add(self, area, severity, message, slide=None, evidence=None):
        rec = {"area": area, "severity": severity, "message": message,
               "slide": slide}
        if evidence:
            rec["evidence"] = evidence
        self.findings.append(rec)

    def gate(self, name, status, detail):
        self.gates[name] = {"status": status, "detail": detail}

    # -------------------------------------------------------------- checks
    def check_package(self):
        n = len(self.prs.slides)
        expected = self.manifest.get("slide_count") or len(self.plan.get("slides", []))
        if self.manifest and expected != n:
            self.add("package", "error",
                     f"manifest slide_count={expected} but deck has {n} slides")
        size_out = (self.prs.slide_width / dk.EMU_IN, self.prs.slide_height / dk.EMU_IN)
        size_tpl = (self.template.slide_width / dk.EMU_IN, self.template.slide_height / dk.EMU_IN)
        if abs(size_out[0] - size_tpl[0]) > 0.01 or abs(size_out[1] - size_tpl[1]) > 0.01:
            self.add("package", "error",
                     f"slide size changed: template {size_tpl} vs output {size_out}")
        self.gate("package", "fail" if any(f["area"] == "package" and f["severity"] == "error"
                                           for f in self.findings) else "pass",
                  {"slides": n, "slide_size_in": [round(v, 3) for v in size_out],
                   "template_slide_size_in": [round(v, 3) for v in size_tpl]})

    def check_theme(self):
        tpl = sorted(t.get("sha256") for t in dk.all_theme_hashes(self.template) if t.get("sha256"))
        out = sorted(t.get("sha256") for t in dk.all_theme_hashes(self.prs) if t.get("sha256"))
        preserved = tpl == out
        if not preserved:
            self.add("theme", "error", "theme XML changed between template and output")
        colors = self.theme.get("colors", {})
        bg = colors.get("lt1") or "#FFFFFF"
        body = colors.get("dk1") or "#000000"
        accent = colors.get("accent1") or body
        ratios = {"body_on_bg": dk.contrast_ratio(body, bg),
                  "accent1_on_bg": dk.contrast_ratio(accent, bg)}
        for name, ratio in ratios.items():
            if ratio < 3.0:
                self.add("theme", "error", f"contrast {name}={ratio} below 3.0")
            elif ratio < 4.5:
                self.add("theme", "warn", f"contrast {name}={ratio} below 4.5 (body text)")
        fonts = {}
        import shutil
        fc = shutil.which("fc-match")
        for label, fam in (("major", self.major), ("minor", self.minor)):
            if fc:
                r = dk.run([fc, "-f", "%{family}|%{file}", fam], timeout=20)
                matched, _, path = (r.get("stdout") or "").partition("|")
                fonts[label] = {"requested": fam, "matched": matched.strip(),
                                "exact": fam.lower() in matched.lower(),
                                "path": path.strip()}
                if fam.lower() not in matched.lower():
                    self.add("theme", "warn",
                             f"theme {label} font {fam!r} is not installed; "
                             f"renderer will substitute {matched.strip()!r}")
            else:
                fonts[label] = {"requested": fam, "matched": None, "exact": None}
        self.gate("theme_preserved", "pass" if preserved else "fail",
                  {"theme_hashes_equal": preserved, "contrast": ratios, "fonts": fonts})

    def check_layouts_and_text(self):
        ok = True
        slide_recs = self.manifest.get("slides", [])
        tpl_layout_parts = set(self.layout_parts)
        overflows, bounds, overlaps = [], [], []
        explicit_fonts = []
        for idx, slide in enumerate(self.prs.slides, start=1):
            rec = slide_recs[idx - 1] if idx - 1 < len(slide_recs) else {}
            layout_part = dk.slide_rel_target(slide, "/slideLayout")
            if layout_part not in tpl_layout_parts:
                self.add("layout", "error",
                         f"slide {idx} uses layout {layout_part} not present in the template",
                         idx)
                ok = False
                continue
            mi, layout = self.layout_parts[layout_part]
            layout_idx = {}
            for ph in layout.placeholders:
                layout_idx[ph.placeholder_format.idx] = dk.ph_type_name(ph)
            for ph in slide.placeholders:
                sidx = ph.placeholder_format.idx
                if sidx not in layout_idx:
                    self.add("layout", "error",
                             f"slide {idx} placeholder idx={sidx} has no layout placeholder",
                             idx)
                    ok = False
                elif layout_idx[sidx] != dk.ph_type_name(ph):
                    self.add("layout", "warn",
                             f"slide {idx} placeholder idx={sidx} type changed "
                             f"{layout_idx[sidx]} -> {dk.ph_type_name(ph)}", idx)
                if (not is_meta_shape(ph)) and dk.placeholder_has_explicit_xfrm(ph):
                    self.add("layout", "warn",
                             f"slide {idx} placeholder idx={sidx} has an explicit "
                             "transform (layout position overridden)", idx)

            # slide bounds
            sw, sh = self.prs.slide_width, self.prs.slide_height
            content_shapes = []
            for shape in slide.shapes:
                if is_meta_shape(shape):
                    continue
                if shape.left is None or shape.top is None:
                    continue
                l, t, w, h = shape.left, shape.top, shape.width, shape.height
                if l < -1000 or t < -1000 or l + w > sw + 1000 or t + h > sh + 1000:
                    bounds.append({"slide": idx, "shape": shape.name,
                                   "rect_in": dk.rect_to_in(l, t, w, h)})
                if not (shape.has_text_frame and shape.text_frame.text.strip()) and not hasattr(shape, "image"):
                    continue
                content_shapes.append(shape)

            # text fit and explicit fonts
            for shape in content_shapes:
                if shape.has_text_frame:
                    self._check_text_fit(idx, slide, layout, shape, overflows)
                    explicit_fonts.extend(self._explicit_fonts(idx, shape))
                if hasattr(shape, "image"):
                    pass
            # overlaps
            for i in range(len(content_shapes)):
                for j in range(i + 1, len(content_shapes)):
                    a, b = content_shapes[i], content_shapes[j]
                    inter = self._intersection(a, b)
                    if inter <= 0:
                        continue
                    amin = (a.width or 0) * (a.height or 0)
                    bmin = (b.width or 0) * (b.height or 0)
                    smaller = max(1, min(amin, bmin))
                    frac = inter / smaller
                    if frac > 0.08:
                        a_pic = hasattr(a, "image")
                        b_pic = hasattr(b, "image")
                        severity = "error" if (a_pic != b_pic) else "warn"
                        overlaps.append({"slide": idx, "a": a.name, "b": b.name,
                                         "fraction_of_smaller": round(frac, 3),
                                         "a_type": shape_type_name(a),
                                         "b_type": shape_type_name(b)})
                        self.add("overlap", severity,
                                 f"slide {idx}: {a.name} overlaps {b.name} "
                                 f"({frac:.0%} of the smaller shape)", idx)
        for b in bounds:
            self.add("bounds", "error",
                     f"slide {b['slide']} shape {b['shape']} extends outside the slide",
                     b["slide"], b["rect_in"])
            ok = False
        for ex in explicit_fonts:
            if ex["typeface"] and not ex["typeface"].startswith("+"):
                self.add("font", "warn",
                         f"slide {ex['slide']} run uses explicit font {ex['typeface']!r} "
                         "instead of the theme font", ex["slide"])
        self.gate("layout_inheritance", "pass" if ok else "fail",
                  {"template_layout_parts": len(tpl_layout_parts),
                   "slides_checked": len(self.prs.slides)})
        self.gate("text_fit", "fail" if any(o["severity"] == "error" for o in overflows) else
                  ("warn" if overflows else "pass"),
                  {"overflow_count": len(overflows), "overflows": overflows,
                   "outside_slide": bounds})
        self.gate("no_overlap", "fail" if any(o for o in overlaps if True) and
                  any(f["area"] == "overlap" and f["severity"] == "error" for f in self.findings)
                  else ("warn" if overlaps else "pass"),
                  {"overlap_count": len(overlaps), "overlaps": overlaps})

    def _explicit_fonts(self, idx, shape):
        out = []
        if not shape.has_text_frame:
            return out
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                t = r.font.name
                if t:
                    out.append({"slide": idx, "typeface": t, "text": r.text[:30]})
        return out

    def _check_text_fit(self, idx, slide, layout, shape, overflows):
        if not shape.has_text_frame:
            return
        text = shape.text_frame.text
        if not text.strip():
            return
        try:
            w_in = (shape.width or 0) / dk.EMU_IN
            h_in = (shape.height or 0) / dk.EMU_IN
        except Exception:
            return
        if w_in <= 0 or h_in <= 0:
            return
        ph_type = dk.ph_type_name(shape) if shape.is_placeholder else "TEXT_BOX"
        base = (dk.base_level_sizes(self.prs, layout, ph_type)
                if shape.is_placeholder else {i: 18 for i in range(5)})
        total = 0.0
        detail = []
        for p in shape.text_frame.paragraphs:
            level = int(p.level or 0)
            sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
            size = max(sizes) if sizes else base.get(min(level, 4), 18)
            text_p = p.text
            lines = self.meas.wrap(text_p, max(0.4, (w_in - 0.2 - 0.24 * level)) * 72,
                                   size, self.major if ph_type in ("TITLE", "CENTER_TITLE") else self.minor)
            h = len(lines) * size * 1.18 / 72.0 + size * 0.35 / 72.0
            total += h
            detail.append({"text": text_p[:50], "size_pt": round(size, 2),
                           "lines": len(lines), "height_in": round(h, 3)})
        if total > h_in + 0.03:
            overflows.append({"slide": idx, "shape": shape.name, "ph_type": ph_type,
                              "estimated_height_in": round(total, 3),
                              "box_h_in": round(h_in, 3),
                              "paragraphs": detail,
                              "severity": "error" if total > h_in + 0.15 else "warn"})
            self.add("text_fit", "error" if total > h_in + 0.15 else "warn",
                     f"slide {idx}: {shape.name} text estimated {total:.2f}in in a "
                     f"{h_in:.2f}in box", idx)

    @staticmethod
    def _intersection(a, b):
        ax0, ay0 = a.left or 0, a.top or 0
        ax1, ay1 = ax0 + (a.width or 0), ay0 + (a.height or 0)
        bx0, by0 = b.left or 0, b.top or 0
        bx1, by1 = bx0 + (b.width or 0), by0 + (b.height or 0)
        dx = max(0, min(ax1, bx1) - max(ax0, bx0))
        dy = max(0, min(ay1, by1) - max(ay0, by0))
        return dx * dy

    def check_content(self):
        slide_recs = self.manifest.get("slides", [])
        problems = []
        for idx, slide in enumerate(self.prs.slides, start=1):
            rec = slide_recs[idx - 1] if idx - 1 < len(slide_recs) else {}
            title_shape = dk.title_placeholder(slide)
            title = title_shape.text_frame.text.strip() if title_shape is not None else ""
            role = rec.get("role", "")
            if role not in ("blank",) and not title:
                problems.append({"slide": idx, "issue": "missing title"})
                self.add("content", "error", f"slide {idx}: empty title", idx)
            if role in ("bullets", "conclusion", "table", "two_col", "references"):
                # any non-meta text shape other than the title counts as body
                # (placeholders and added fallback text boxes alike)
                body = [s for s in slide.shapes
                        if s is not title_shape and not is_meta_shape(s) and
                        s.has_text_frame and s.text_frame.text.strip()]
                tables = [s for s in slide.shapes if getattr(s, "has_table", False)]
                if not body and not tables:
                    problems.append({"slide": idx, "issue": "missing body"})
                    self.add("content", "error", f"slide {idx}: no body text", idx)
            if not slide.has_notes_slide or not slide.notes_slide.notes_text_frame.text.strip():
                self.add("content", "warn", f"slide {idx}: speaker notes are empty", idx)
            elif "[Evidence]" not in slide.notes_slide.notes_text_frame.text and role != "title":
                self.add("content", "warn", f"slide {idx}: notes have no [Evidence] block", idx)
        # evidence coverage
        plan_slides = self.plan.get("slides", [])
        covered = 0
        for i, s in enumerate(plan_slides):
            if s.get("evidence"):
                covered += 1
            else:
                self.add("evidence", "warn",
                         f"plan slide {i + 1} has no evidence locator", None)
        total = len(plan_slides) or 1
        self.gate("content_coverage",
                  "fail" if any(p["issue"].startswith("missing") for p in problems) else "pass",
                  {"plan_slides": len(plan_slides), "with_evidence": covered,
                   "coverage": round(covered / total, 3), "problems": problems})

    def check_figures(self):
        issues = 0
        records = []
        plan_figs = []
        for pit, s in enumerate(self.plan.get("slides", []), start=1):
            if s.get("figure"):
                plan_figs.append((pit, s["figure"]))
            for im in s.get("images") or []:
                plan_figs.append((pit, im))
        fignum = []
        for idx, slide in enumerate(self.prs.slides, start=1):
            pics = []
            for shape in slide.shapes:
                if hasattr(shape, "image"):
                    try:
                        px = shape.image.size
                        crop = [round(shape.crop_left, 4), round(shape.crop_right, 4),
                                round(shape.crop_top, 4), round(shape.crop_bottom, 4)]
                        w_in = (shape.width or 0) / dk.EMU_IN
                        h_in = (shape.height or 0) / dk.EMU_IN
                        native_ar = px[0] / px[1] if px[1] else None
                        disp_ar = w_in / h_in if h_in else None
                        ar_diff = abs(native_ar - disp_ar) / native_ar if native_ar else 0
                        dpi = px[0] / w_in if w_in else None
                        rec = {"slide": idx, "name": shape.name, "px": list(px),
                               "display_in": [round(w_in, 3), round(h_in, 3)],
                               "aspect_native": round(native_ar, 4),
                               "aspect_display": round(disp_ar, 4),
                               "aspect_delta": round(ar_diff, 4),
                               "crop": crop, "effective_dpi": round(dpi, 1) if dpi else None}
                        pics.append(rec)
                        records.append(rec)
                        if ar_diff > 0.01:
                            issues += 1
                            self.add("figure", "error",
                                     f"slide {idx}: picture {shape.name} aspect ratio "
                                     f"changed {native_ar:.3f}->{disp_ar:.3f}", idx)
                        if any(abs(c) > 0.0005 for c in crop):
                            issues += 1
                            self.add("figure", "error",
                                     f"slide {idx}: picture {shape.name} is cropped", idx)
                        if dpi and dpi < 100:
                            self.add("figure", "warn",
                                     f"slide {idx}: picture effective {dpi:.0f} dpi (<100)", idx)
                    except Exception as e:
                        self.add("figure", "warn", f"slide {idx}: picture unreadable: {e}", idx)
            rec = self.manifest.get("slides", [])[idx - 1] if idx - 1 < len(self.manifest.get("slides", [])) else {}
            expected = 1 if rec.get("figure_spec") else 0
            expected += len(rec.get("images_spec") or [])
            if len(pics) != expected:
                issues += 1
                self.add("figure", "error",
                         f"slide {idx}: expected {expected} picture(s), found {len(pics)}", idx)
            # caption numbers on the slide
            texts = [all_text_of_shape(s) for s in slide.shapes if s.has_text_frame]
            joined = "\n".join(texts)
            for m in re.finditer(r"(Figure|Table)\s+([0-9]+[A-Za-z]?)", joined):
                fignum.append({"slide": idx, "kind": m.group(1), "number": m.group(2)})
        # sequence by kind
        for kind in ("Figure", "Table"):
            seen = [f for f in fignum if f["kind"] == kind]
            # unique per slide
            uniq = []
            for s in seen:
                if not any(u["number"] == s["number"] and u["slide"] == s["slide"] for u in uniq):
                    uniq.append(s)
            nums = [int(re.sub(r"[^0-9]", "", u["number"]) or 0) for u in uniq]
            if nums and nums != list(range(1, len(nums) + 1)):
                self.add("figure", "warn",
                         f"{kind} numbering is not sequential in reading order: {nums}")
        # caption text vs source
        if self.source_index:
            src_caps = {}
            for src in self.source_index.get("sources", []):
                for c in src.get("captions", []):
                    src_caps.setdefault((c["kind"], c["number"]), c["text"])
            for pit, fig in plan_figs:
                kind = "figure" if "figure" in str(fig.get("number", "Figure")).lower() else "table"
                number = str(fig.get("number", "")).strip()
                cap = str(fig.get("caption", "")).strip()
                if not cap:
                    self.add("figure", "warn", f"plan slide {pit}: figure has no caption text")
                    continue
                src = src_caps.get((kind, number))
                if src is None:
                    self.add("figure", "warn",
                             f"plan slide {pit}: {number} not found in source captions", None)
                    continue
                a = norm(re.sub(r"^(Figure|Table)\s*[0-9A-Za-z]+[.:\s]*", "", cap))
                b = norm(re.sub(r"^(Figure|Table)\s*[0-9A-Za-z]+[.:\s]*", "", src))
                if a and b and a not in b and b not in a:
                    overlap = len(set(a.split()) & set(b.split())) / max(1, len(set(b.split())))
                    if overlap < 0.7:
                        self.add("figure", "error",
                                 f"slide {pit}: caption differs from the source caption "
                                 f"({overlap:.0%} token overlap)", None,
                                 {"slide_caption": cap[:160], "source_caption": src[:160]})
        self.gate("figure_integrity", "fail" if issues else "pass",
                  {"pictures": records, "issues": issues,
                   "numbers_seen": fignum[:40]})

    def check_readability(self):
        """Every slide's effective type size is at or above the readable floor.

        Body text floor comes from plan.meta.min_body_pt (default 14 pt), titles
        from min_title_pt (default 22 pt); captions, footers and any auxiliary
        text may go no lower than 9 pt. Explicit run sizes win; otherwise the
        layout/master style inherited by the placeholder decides. This is the
        check that forbids "shrink until it fits" solutions.
        """
        meta = (self.plan.get("meta", {}) or {})
        floor_body = float(meta.get("min_body_pt", 14) or 14)
        floor_title = float(meta.get("min_title_pt", 22) or 22)
        floor_aux = 9.0
        violations, per_slide = [], []
        for idx, slide in enumerate(self.prs.slides, start=1):
            layout = slide.slide_layout
            slide_min = {"slide": idx, "body": None, "title": None, "aux": None}
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                text = shape.text_frame.text
                if not text.strip():
                    continue
                ph_type = dk.ph_type_name(shape) if shape.is_placeholder else "TEXT_BOX"
                base = (dk.base_level_sizes(self.prs, layout, ph_type)
                        if shape.is_placeholder else {i: 18 for i in range(5)})
                for p in shape.text_frame.paragraphs:
                    if not p.text.strip():
                        continue
                    level = min(int(p.level or 0), 4)
                    sizes = [r.font.size.pt for r in p.runs
                             if r.font.size is not None]
                    size = max(sizes) if sizes else base.get(level)
                    if size is None:
                        size = base.get(0, 18)
                    size = float(size)
                    if ph_type in ("TITLE", "CENTER_TITLE"):
                        kind, floor = "title", floor_title
                    elif ph_type in ("SUBTITLE", "FOOTER", "SLIDE_NUMBER", "DATE"):
                        kind, floor = "aux", floor_aux
                    elif ph_type in dk.CONTENT_TYPES:
                        kind, floor = "body", floor_body
                    else:
                        kind, floor = "aux", floor_aux
                    if slide_min[kind] is None or size < slide_min[kind]:
                        slide_min[kind] = round(size, 2)
                    if size < floor - 0.01:
                        violations.append({
                            "slide": idx, "shape": shape.name, "kind": kind,
                            "size_pt": round(size, 2), "floor_pt": floor,
                            "text": p.text[:60]})
                        self.add("readability", "error",
                                 f"slide {idx}: {kind} text at {size:.1f}pt is below "
                                 f"the {floor:.0f}pt floor", idx)
            per_slide.append(slide_min)
        self.gate("readability", "fail" if violations else "pass",
                  {"body_floor_pt": floor_body, "title_floor_pt": floor_title,
                   "aux_floor_pt": floor_aux, "violations": violations,
                   "per_slide_min_pt": per_slide})

    def check_batch(self):
        problems = []
        footer = (self.plan.get("meta", {}) or {}).get("footer", "")
        page_numbers = (self.plan.get("meta", {}) or {}).get("page_numbers", True)
        slide_recs = self.manifest.get("slides", [])
        for idx, slide in enumerate(self.prs.slides, start=1):
            rec = slide_recs[idx - 1] if idx - 1 < len(slide_recs) else {}
            if rec.get("role") == "title":
                continue
            texts = [all_text_of_shape(s) for s in slide.shapes if s.has_text_frame]
            if footer and not any(footer in t for t in texts):
                problems.append({"slide": idx, "issue": "footer missing"})
                self.add("batch", "warn", f"slide {idx}: footer text missing", idx)
            if page_numbers:
                has_num = False
                ph = dk.find_slide_placeholder(slide, "SLIDE_NUMBER")
                if ph is not None:
                    xml = ph._element.xml
                    if 'type="slidenum"' in xml or str(idx) in ph.text_frame.text:
                        has_num = True
                if not has_num and str(idx) in " ".join(texts):
                    has_num = True
                if not has_num:
                    problems.append({"slide": idx, "issue": "page number missing"})
                    self.add("batch", "warn", f"slide {idx}: page number missing", idx)
        # title geometry by layout
        groups = {}
        for idx, slide in enumerate(self.prs.slides, start=1):
            layout_part = dk.slide_rel_target(slide, "/slideLayout")
            t = dk.title_placeholder(slide)
            if t is None:
                continue
            key = (layout_part, round(t.left or 0), round(t.top or 0),
                   round(t.width or 0), round(t.height or 0))
            groups.setdefault(layout_part, set()).add(key[1:])
        for layout_part, geoms in groups.items():
            if len(geoms) > 1:
                self.add("batch", "warn",
                         f"title geometry differs across slides using {layout_part}: {sorted(geoms)}")
        self.gate("batch_consistency", "pass" if not problems else "warn",
                  {"issues": problems, "footer": footer, "page_numbers": page_numbers})

    def check_grounding(self):
        has_source = bool(self.source_index and any(
            norm(s.get("full_text", "")) for s in self.source_index.get("sources", [])))
        if not has_source:
            self.gate("grounding", "warn",
                      {"available": False,
                       "reason": "no indexed source text (starting-deck-only or empty index)"})
            self.add("grounding", "warn",
                     "source text unavailable; numeric grounding not verified "
                     "(starting-deck content must be checked by the author)")
            return
        full = "\n".join(s.get("full_text", "") for s in self.source_index.get("sources", []))
        full_norm = norm(full)
        srcs = self.source_index.get("sources", [])
        primary = next((s for s in srcs
                        if "paper" in Path(s.get("path", "")).name.lower()), None)
        primary = primary or (srcs[0] if srcs else {"pages": []})
        page_text = {}
        for pg in primary.get("pages", []):
            page_text[int(pg.get("page", 0))] = norm(pg.get("text", ""))
        # evidence quotes and page locators
        quote_issues = 0
        for i, s in enumerate(self.plan.get("slides", []), start=1):
            for ev in s.get("evidence") or []:
                if not isinstance(ev, dict):
                    continue
                ref = str(ev.get("ref") or ev.get("source") or "")
                quote = str(ev.get("quote") or "")
                m = PAGE_REF_RE.search(ref)
                if m:
                    pno = int(m.group(1))
                    if pno not in page_text:
                        self.add("grounding", "warn",
                                 f"plan slide {i}: evidence page {pno} does not exist", None)
                        quote_issues += 1
                if quote:
                    q = norm(quote)
                    if q and q not in full_norm:
                        quote_issues += 1
                        self.add("grounding", "warn",
                                 f"plan slide {i}: evidence quote is not verbatim in the "
                                 "source; verify before presenting", None,
                                 {"quote": quote[:120]})
                    elif m and q not in page_text.get(int(m.group(1)), ""):
                        self.add("grounding", "warn",
                                 f"plan slide {i}: quote found in source but not on cited "
                                 f"page {m.group(1)}", None, {"quote": quote[:120]})
        # numeric grounding on the rendered slide content
        slide_recs = self.manifest.get("slides", [])
        ungrounded = []
        for idx, slide in enumerate(self.prs.slides, start=1):
            chunks = []
            t = dk.title_placeholder(slide)
            if t is not None:
                chunks.append(t.text_frame.text)
            for shape in slide.shapes:
                if is_meta_shape(shape):
                    continue
                if shape.has_text_frame:
                    chunks.append(all_text_of_shape(shape))
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            chunks.append(cell.text)
            if (slide_recs[idx - 1].get("role") if idx - 1 < len(slide_recs) else "") == "title":
                continue
            text = "\n".join(chunks)
            for tok in num_tokens(text):
                if tok and tok not in full_norm.replace(",", ""):
                    # allow page/slide numbers and plain list markers
                    if tok in {"1", "2", "3", "4", "5", "6", "7", "8", "9", "10"}:
                        continue
                    ungrounded.append({"slide": idx, "number": tok})
        if ungrounded:
            for u in ungrounded:
                self.add("grounding", "error",
                         f"slide {u['slide']}: number {u['number']} not found in the source",
                         u["slide"])
        self.gate("grounding", "fail" if ungrounded else
                  ("warn" if quote_issues else "pass"),
                  {"available": True, "ungrounded_numbers": ungrounded,
                   "quote_issues": quote_issues})

    def check_render(self):
        if not self.render:
            self.gate("export_render", "warn",
                      {"available": False, "reason": "no render_report.json supplied"})
            return
        status = self.render.get("status")
        self.gate("export_render", "pass" if status == "ok" else "fail",
                  {"status": status, "pdf": self.render.get("pdf"),
                   "pages": self.render.get("page_count"),
                   "expected_pages": len(self.prs.slides),
                   "fonts": self.render.get("fonts"),
                   "substitutions": self.render.get("substitutions"),
                   "per_slide_issues": self.render.get("issue_count", 0)})
        for issue in self.render.get("issues", []):
            self.add("render", issue.get("severity", "warn"),
                     f"render slide {issue.get('slide')}: {issue.get('message')}",
                     issue.get("slide"))

    def run(self):
        self.check_package()
        self.check_theme()
        self.check_layouts_and_text()
        self.check_content()
        self.check_figures()
        self.check_readability()
        self.check_batch()
        self.check_grounding()
        self.check_render()
        fail = any(g["status"] == "fail" for g in self.gates.values())
        warn = any(g["status"] == "warn" for g in self.gates.values())
        status = "failed" if fail else ("partial" if warn else "success")
        out = {
            "case_id": self.plan.get("case_id"),
            "generated_utc": dk.now_iso(),
            "status": status,
            "gates": self.gates,
            "findings": self.findings,
            "counts": {"errors": sum(1 for f in self.findings if f["severity"] == "error"),
                       "warnings": sum(1 for f in self.findings if f["severity"] == "warn")},
            "files": {"pptx": self.args.pptx, "template": self.args.template,
                      "plan": self.args.plan, "manifest": self.args.manifest},
            "limitations": [] if self.source_index else
            ["no source index: numeric/quote grounding not verified"],
        }
        dk.jdump(self.args.out, out)
        md = [f"# Deck audit — {out['case_id']}", "",
              f"Status: **{status}** · errors {out['counts']['errors']} · "
              f"warnings {out['counts']['warnings']}", "", "## Gates", ""]
        for name, g in self.gates.items():
            md.append(f"- **{name}**: {g['status']}")
        if self.findings:
            md += ["", "## Findings", ""]
            for f in self.findings[:80]:
                slide = f" (slide {f['slide']})" if f.get("slide") else ""
                md.append(f"- `{f['severity']}` **{f['area']}**{slide}: {f['message']}")
        if self.args.md_out:
            Path(self.args.md_out).write_text("\n".join(md) + "\n", encoding="utf-8")
        print(f"audit {status}: errors={out['counts']['errors']} "
              f"warnings={out['counts']['warnings']} -> {self.args.out}")
        return 0 if status != "failed" else 1


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--template", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--manifest", default=None)
    ap.add_argument("--build-log", default=None)
    ap.add_argument("--source-index", default=None)
    ap.add_argument("--render-report", default=None)
    ap.add_argument("--out", required=True)
    ap.add_argument("--md-out", default=None)
    ap.add_argument("--work", default="work")
    args = ap.parse_args()
    aud = Auditor(args)
    sys.exit(aud.run())


if __name__ == "__main__":
    main()
