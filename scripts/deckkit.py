"""deckkit — shared helpers for the academic-ppt-template-adapter skill.

Pure standard library + python-pptx + lxml + Pillow (+ optional cairosvg/PyMuPDF).
All functions that read a template/plan treat them as data; no code is imported
from the input tree.
"""
from __future__ import annotations

import copy
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import uuid
from pathlib import Path

from lxml import etree

from pptx import Presentation
from pptx.util import Emu, Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.dml.color import MSO_THEME_COLOR
from pptx.oxml.ns import qn

EMU_IN = 914400.0
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

ROLE_REQUIRE = {
    "title": {"title": 1, "content": 0, "subtitle": 1, "picture": 0},
    "section": {"title": 1, "content": 1, "subtitle": 0, "picture": 0},
    "bullets": {"title": 1, "content": 1, "subtitle": 0, "picture": 0},
    "two_col": {"title": 1, "content": 2, "subtitle": 0, "picture": 0},
    "figure": {"title": 1, "content": 1, "subtitle": 0, "picture": 1},
    "table": {"title": 1, "content": 1, "subtitle": 0, "picture": 0},
    "conclusion": {"title": 1, "content": 1, "subtitle": 0, "picture": 0},
    "references": {"title": 1, "content": 1, "subtitle": 0, "picture": 0},
    "blank": {"title": 0, "content": 0, "subtitle": 0, "picture": 0},
}

# Layout xml `type` hints by role (standard PowerPoint layout types).
TYPE_HINTS = {
    "title": ["title"],
    "section": ["secHead"],
    "bullets": ["obj", "tx"],
    "two_col": ["twoObj", "twoTxTwoObj", "twoTx"],
    "figure": ["picTx", "objTx"],
    "table": ["obj", "tx"],
    "conclusion": ["obj", "tx"],
    "references": ["obj", "tx"],
    "blank": ["blank"],
}

# Bilingual layout-name keywords, used when a template has custom layouts.
NAME_HINTS = {
    "title": ["title slide", "cover", "title", "封面", "标题页", "首页"],
    "section": ["section", "divider", "章节", "过渡", "节标题"],
    "bullets": ["content", "text", "bullet", "正文", "内容", "要点"],
    "two_col": ["two content", "two column", "comparison", "两栏", "双栏", "对比"],
    "figure": ["picture", "image", "figure", "图文", "图片", "图注"],
    "table": ["table", "表格"],
    "conclusion": ["conclusion", "summary", "结论", "总结"],
    "references": ["reference", "bibliography", "参考文献"],
    "blank": ["blank", "空白"],
}


# ---------------------------------------------------------------- basic io
def jdump(path, obj):
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
        f.write("\n")


def jload(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        return default


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_bytes(b):
    return hashlib.sha256(b).hexdigest()


def now_iso():
    from datetime import datetime, timezone
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def run(cmd, cwd=None, env=None, timeout=240):
    """Run a subprocess, never raise on non-zero; return a record."""
    try:
        p = subprocess.run(cmd, cwd=cwd, env=env, timeout=timeout,
                           capture_output=True, text=True)
        return {"cmd": cmd if isinstance(cmd, list) else [cmd],
                "returncode": p.returncode, "stdout": p.stdout[-8000:],
                "stderr": p.stderr[-8000:], "timeout": False}
    except FileNotFoundError as e:
        return {"cmd": cmd, "returncode": 127, "stdout": "",
                "stderr": f"not found: {e}", "timeout": False}
    except subprocess.TimeoutExpired:
        return {"cmd": cmd, "returncode": 124, "stdout": "",
                "stderr": f"timeout after {timeout}s", "timeout": True}


# ---------------------------------------------------------------- units
def inches(v):
    return None if v is None else round(v / EMU_IN, 4)


def emu(inches_value):
    return int(round(inches_value * EMU_IN))


def rect_to_in(left, top, width, height):
    if left is None:
        left = 0
    if top is None:
        top = 0
    if width is None:
        width = 0
    if height is None:
        height = 0
    return [inches(left), inches(top), inches(width), inches(height)]


# ---------------------------------------------------------------- theme
def _color_from_node(node):
    if node is None:
        return None
    child = node[0] if len(node) else None
    if child is None:
        return None
    tag = etree.QName(child).localname
    if tag == "srgbClr":
        return "#" + (child.get("val") or "").upper()
    if tag == "sysClr":
        return "#" + (child.get("lastClr") or "000000").upper()
    return None


def theme_info(prs, master_index=0):
    master = prs.slide_masters[master_index]
    theme_rel = None
    for rel in master.part.rels.values():
        if rel.reltype.endswith("/theme"):
            theme_rel = rel
            break
    if theme_rel is None:
        return {"error": "master has no theme relationship", "master_index": master_index}
    part = theme_rel.target_part
    blob = part.blob
    root = etree.fromstring(blob)
    ns = {"a": NS_A}
    clr = root.find(".//a:clrScheme", ns)
    colors = {}
    if clr is not None:
        for node in clr:
            name = etree.QName(node).localname
            colors[name] = _color_from_node(node)
    fonts = {}
    for key, path in (("major", "/a:majorFont"), ("minor", "/a:minorFont")):
        node = root.find(".//a:fontScheme" + path, ns)
        rec = {}
        if node is not None:
            for tag in ("latin", "ea", "cs"):
                el = node.find("a:" + tag, ns)
                if el is not None:
                    rec[tag] = el.get("typeface") or ""
            scripts = {}
            for el in node.findall("a:font", ns):
                scripts[el.get("script")] = el.get("typeface")
            rec["scripts"] = scripts
        fonts[key] = rec
    return {
        "master_index": master_index,
        "theme_part": str(part.partname),
        "sha256": sha256_bytes(blob),
        "colors": colors,
        "fonts": fonts,
        "size_bytes": len(blob),
    }


def all_theme_hashes(prs):
    out = []
    for i, master in enumerate(prs.slide_masters):
        info = theme_info(prs, i)
        out.append({"master_index": i, "theme_part": info.get("theme_part"),
                    "sha256": info.get("sha256"), "fonts": info.get("fonts"),
                    "colors": info.get("colors")})
    return out


def hex_to_rgb(value):
    value = (value or "#000000").lstrip("#")
    if len(value) == 6:
        return tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))
    return (0, 0, 0)


def relative_luminance(rgb):
    def chan(c):
        c = c / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (chan(x) for x in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast_ratio(fg, bg):
    l1, l2 = relative_luminance(hex_to_rgb(fg)), relative_luminance(hex_to_rgb(bg))
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


# ---------------------------------------------------------------- layout model
TITLE_TYPES = {"TITLE", "CENTER_TITLE"}
CONTENT_TYPES = {"BODY", "OBJECT", "SUBTITLE", "TABLE"}
PIC_TYPES = {"PICTURE"}
META_TYPES = {"DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"}


def ph_type_name(ph):
    t = ph.placeholder_format.type
    return t.name if t is not None else "NONE"


def ph_record(ph):
    return {
        "idx": ph.placeholder_format.idx,
        "type": ph_type_name(ph),
        "name": ph.name,
        "rect_in": rect_to_in(ph.left, ph.top, ph.width, ph.height),
    }


def _is_meta(ph):
    return ph_type_name(ph) in META_TYPES or ph.placeholder_format.idx in (10, 11, 12)


def layout_info(layout, master_index=None):
    phs = []
    for ph in layout.placeholders:
        rec = ph_record(ph)
        rec["is_meta"] = _is_meta(ph)
        rec["is_title"] = rec["type"] in TITLE_TYPES
        rec["is_content"] = rec["type"] in CONTENT_TYPES and not rec["is_meta"]
        rec["is_picture"] = rec["type"] in PIC_TYPES
        phs.append(rec)
    title = [p for p in phs if p["is_title"]]
    content = [p for p in phs if p["is_content"]]
    picture = [p for p in phs if p["is_picture"]]
    subtitle = [p for p in phs if p["type"] == "SUBTITLE"]
    xs = sorted({round(p["rect_in"][0], 2) for p in content})
    return {
        "name": layout.name,
        "xml_type": layout._element.get("type") or "custom",
        "part": str(layout.part.partname),
        "master_index": master_index,
        "placeholders": phs,
        "n_title": len(title),
        "n_content": len(content),
        "n_picture": len(picture),
        "n_subtitle": len(subtitle),
        "content_columns": len(xs),
        "is_vertical": "Vertical" in (layout.name or "") or
                       (layout._element.get("type") in ("vertTx", "vertTitleAndTx")),
        "title_rect": title[0]["rect_in"] if title else None,
        "content_rects": [p["rect_in"] for p in content],
        "picture_rect": picture[0]["rect_in"] if picture else None,
        "meta_rects": {p["type"]: p["rect_in"] for p in phs if p["is_meta"]},
    }


def all_layouts(prs):
    out = []
    for mi, master in enumerate(prs.slide_masters):
        for layout in master.slide_layouts:
            info = layout_info(layout, mi)
            info["layout_obj"] = layout  # not JSON serialisable; strip before dump
            out.append(info)
    return out


def strip_layout_objs(infos):
    clean = []
    for info in infos:
        rec = {k: v for k, v in info.items() if k != "layout_obj"}
        clean.append(rec)
    return clean


def find_layout(prs, name):
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            if (layout.name or "").strip().lower() == (name or "").strip().lower():
                return layout
    return None


def layout_by_part(prs, partname):
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            if str(layout.part.partname) == partname:
                return layout
    return None


# ---------------------------------------------------------------- layout matching
def _name_score(name, role):
    low = (name or "").lower()
    score = 0
    for kw in NAME_HINTS.get(role, []):
        if kw.lower() in low:
            score += 12
    return score


def score_layout(info, role, allow_picture_fallback=True):
    req = ROLE_REQUIRE.get(role, ROLE_REQUIRE["bullets"])
    if info["is_vertical"]:
        return -999
    if req["title"] and info["n_title"] < req["title"]:
        return -999
    if req["content"] and info["n_content"] < req["content"]:
        # allow two-column text to be synthesised with text boxes only as fallback
        if not (role == "two_col" and allow_picture_fallback and info["n_content"] >= 1):
            if not (role == "figure" and allow_picture_fallback):
                return -999
    if req["picture"] and info["n_picture"] < 1:
        if not allow_picture_fallback:
            return -999
    score = 100
    if info["xml_type"] in TYPE_HINTS.get(role, []):
        score += 40
    score += _name_score(info["name"], role)
    if req["subtitle"]:
        score += 15 if info["n_subtitle"] else -10
    if req["picture"] and info["n_picture"]:
        score += 30
    if role == "two_col":
        score += 15 if info["n_content"] >= 2 else -20
    if role == "figure" and info["n_picture"] == 0:
        score -= 25
    # prefer layouts with a small amount of extra structure
    score -= 3 * max(0, info["n_content"] - max(req["content"], 1))
    if info["xml_type"] in ("blank",) and role != "blank":
        score -= 15
    return score


def choose_layout(prs, role, layout_hint=None, allow_picture_fallback=True,
                  title_fit=None):
    infos = all_layouts(prs)
    slide_w = prs.slide_width / EMU_IN
    slide_h = prs.slide_height / EMU_IN
    if layout_hint:
        exact = [i for i in infos if (i["name"] or "").strip().lower() == layout_hint.strip().lower()]
        if exact and (title_fit is None or title_fit(exact[0])):
            return exact[0], "explicit_name", []
        # fuzzy name (only when the explicit hint is usable)
        import difflib
        best = max(infos, key=lambda i: difflib.SequenceMatcher(
            None, (i["name"] or "").lower(), layout_hint.lower()).ratio())
        ratio = difflib.SequenceMatcher(None, (best["name"] or "").lower(),
                                        layout_hint.lower()).ratio()
        if ratio >= 0.72 and (title_fit is None or title_fit(best)):
            return best, "explicit_name_fuzzy", [f"layout_hint {layout_hint!r} -> {best['name']!r} ({ratio:.2f})"]

    def rank(info):
        score = score_layout(info, role, allow_picture_fallback)
        if score <= -100:
            return score
        if role == "figure":
            # A claim title needs a readable top title box; bottom titles are
            # common in picture+caption layouts but fit only very short titles.
            tr = info.get("title_rect")
            if tr:
                if tr[1] > slide_h * 0.45:
                    score -= 60
                if tr[2] >= slide_w * 0.55:
                    score += 25
                if tr[3] >= 0.9:
                    score += 15
                if tr[1] <= slide_h * 0.25:
                    score += 10
            if info["n_picture"] and tr and tr[1] <= slide_h * 0.45:
                score += 20
            elif info["n_content"] >= 1:
                score += 10
        return score

    ranked = sorted(infos, key=rank, reverse=True)
    if title_fit is not None:
        fitting = [i for i in ranked if rank(i) > -100 and title_fit(i)]
        if fitting:
            ranked = fitting + [i for i in ranked if i not in fitting]
    if ranked and rank(ranked[0]) > -100:
        warnings = []
        if rank(ranked[0]) < 100:
            warnings.append("layout selected by signature with substitutions")
        return ranked[0], "signature", warnings
    # last resort: a blank-ish layout, content will be added as text boxes
    blank = [i for i in infos if i["xml_type"] == "blank"] or infos
    best = blank[0]
    return best, "fallback_blank", ["no layout matched role; using blank + text boxes"]


# ---------------------------------------------------------------- text metrics
class Measurer:
    """Measure text with real font files when available, safe fallback otherwise."""

    def __init__(self, workdir=None):
        self.workdir = Path(workdir or "/tmp")
        self._fonts = {}
        self._paths = {}
        self._fc = shutil.which("fc-match")
        self._pil_font = None
        try:
            from PIL import ImageFont
            self._pil_font = ImageFont
        except Exception:
            self._pil_font = None

    def font_path(self, family):
        family = (family or "").strip()
        if not family:
            family = "DejaVu Sans"
        if family in self._paths:
            return self._paths[family]
        path = None
        if self._fc:
            r = run([self._fc, "-f", "%{file}", family], timeout=20)
            candidate = (r.get("stdout") or "").strip()
            if r["returncode"] == 0 and candidate and os.path.exists(candidate):
                path = candidate
        if not path:
            for cand in ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                         "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"):
                if os.path.exists(cand):
                    path = cand
                    break
        self._paths[family] = path
        return path

    def cjk_path(self):
        for fam in ("Droid Sans Fallback", "Noto Sans CJK SC", "Noto Sans SC",
                    "WenQuanYi Zen Hei", "Source Han Sans SC"):
            p = self.font_path(fam)
            if p and "DroidSansFallback" in p.replace(" ", "") or (p and "CJK" in p):
                return p
        return self.font_path("Droid Sans Fallback")

    def _pil(self, path, size):
        key = (path, size)
        if key not in self._fonts:
            if not path or self._pil_font is None:
                self._fonts[key] = None
            else:
                try:
                    self._fonts[key] = self._pil_font.truetype(path, max(1, int(size)))
                except Exception:
                    self._fonts[key] = None
        return self._fonts[key]

    def width_pt(self, text, size_pt, family):
        if not text:
            return 0.0
        if any(ord(c) > 0x2E80 for c in text):
            path = self.cjk_path() or self.font_path(family)
        else:
            path = self.font_path(family)
        f = self._pil(path, size_pt) if path else None
        if f is not None:
            try:
                return float(f.getlength(text))
            except Exception:
                pass
        # conservative fallback metrics (em fractions)
        w = 0.0
        for c in text:
            o = ord(c)
            if o > 0x2E80:
                w += 1.0
            elif c in " .,:;'`|!":
                w += 0.28
            elif c.isupper() or c.isdigit():
                w += 0.60
            else:
                w += 0.52
        return w * size_pt

    def tokens(self, text):
        """Return [(token, is_space)]; CJK chars are individual tokens."""
        out = []
        buf = ""
        for c in text:
            if ord(c) > 0x2E80:
                if buf:
                    out.append((buf, False))
                    buf = ""
                out.append((c, False))
            elif c == " ":
                if buf:
                    out.append((buf, False))
                    buf = ""
                out.append((" ", True))
            else:
                buf += c
        if buf:
            out.append((buf, False))
        return out

    def wrap(self, text, width_pt, size_pt, family):
        lines = []
        for hard in str(text).split("\n"):
            toks = self.tokens(hard)
            cur, curw = "", 0.0
            for tok, is_space in toks:
                if is_space:
                    if cur:
                        cur += " "
                        curw += self.width_pt(" ", size_pt, family)
                    continue
                tw = self.width_pt(tok, size_pt, family)
                if tw > width_pt and len(tok) > 1:
                    # break a long unspaced token character by character
                    for ch in tok:
                        cw = self.width_pt(ch, size_pt, family)
                        if cur and curw + cw > width_pt:
                            lines.append(cur.rstrip())
                            cur, curw = ch, cw
                        else:
                            cur += ch
                            curw += cw
                    continue
                if cur and curw + tw > width_pt:
                    lines.append(cur.rstrip())
                    cur, curw = tok, tw
                else:
                    cur += tok
                    curw += tw
            lines.append(cur.rstrip())
        return lines or [""]


def _level_sizes_from_lst(lst):
    sizes = {}
    if lst is None:
        return sizes
    for i in range(1, 6):
        el = lst.find(f".//a:lvl{i}pPr/a:defRPr", {"a": NS_A})
        if el is not None and el.get("sz"):
            sizes[i - 1] = int(el.get("sz")) / 100.0
    return sizes


def base_level_sizes(prs, layout, ph_type_name_value):
    """Best-effort effective font sizes per paragraph level (pt)."""
    master = prs.slide_masters[0]
    ns = {"a": NS_A, "p": NS_P}
    is_title = ph_type_name_value in TITLE_TYPES
    sizes = {}
    if layout is not None:
        for ph in layout.placeholders:
            if ph_type_name(ph) != ph_type_name_value:
                continue
            txBody = ph._element.find("p:txBody", ns)
            if txBody is not None:
                sizes.update(_level_sizes_from_lst(txBody.find("a:lstStyle", ns)))
            break
    if not sizes:
        txStyles = master._element.find(".//p:txStyles", ns)
        if txStyles is not None:
            key = "p:titleStyle" if is_title else "p:bodyStyle"
            node = txStyles.find(key, ns)
            if node is not None:
                sizes.update(_level_sizes_from_lst(node))
    defaults = [32, 28, 24, 20, 18] if is_title else [20, 18, 16, 14, 12]
    for i in range(5):
        if i not in sizes:
            sizes[i] = sizes.get(i - 1, defaults[i]) * (1.0 if i == 0 else 0.9)
    return sizes


def estimate_height(meas, paragraphs, width_in, base_sizes, scale, family, line_spacing=1.2):
    """Estimate rendered height in inches for a list of paragraph dicts."""
    total = 0.0
    details = []
    for para in paragraphs:
        level = int(para.get("level", 0))
        size = max(1.0, base_sizes.get(min(level, 4), base_sizes.get(0, 18))) * scale
        indent_in = 0.24 * level
        usable_w = max(0.4, width_in - 0.2 - indent_in) * 72.0
        text = para.get("text", "")
        lines = meas.wrap(text, usable_w, size, family)
        h = len(lines) * size * line_spacing / 72.0
        h += size * 0.35 / 72.0  # paragraph spacing
        total += h
        details.append({"text": text[:60], "size_pt": round(size, 2),
                        "lines": len(lines), "height_in": round(h, 3)})
    return total, details


def fit_paragraphs(meas, paragraphs, box_w_in, box_h_in, base_sizes, family,
                   min_pt=14.0, factors=None):
    """Return (scale, overflow, estimate_details, chosen_sizes).

    The scale may exceed 1.0 when the template's inherited style is itself
    below the readable floor: the floor wins over inheritance, and the caller
    paginates rather than shrinking below it. Without this, a template whose
    body style is 12 pt could only "fit" by writing 6-12 pt text.
    """
    factors = factors or [1.0, 0.95, 0.9, 0.85, 0.8, 0.75, 0.7, 0.65, 0.6, 0.55, 0.5]
    levels = [min(int(p.get("level", 0)), 4) for p in paragraphs
              if p.get("text", "").strip()]
    required = max([min_pt / max(1.0, base_sizes.get(l, 18)) for l in levels] + [1.0])
    cand = sorted({round(x, 3) for x in
                   list(factors) + [required, required + 0.05, required + 0.1,
                                    required + 0.15, required + 0.2, required + 0.3]})
    cand = [f for f in cand if f >= required - 0.001]
    last = None
    for f in cand:
        height, details = estimate_height(meas, paragraphs, box_w_in, base_sizes, f, family)
        chosen = {k: round(v * f, 1) for k, v in base_sizes.items()}
        last = (f, height, details, chosen)
        if height <= box_h_in - 0.02:
            return f, False, details, chosen, height
    if last is None:
        f = required
        height, details = estimate_height(meas, paragraphs, box_w_in, base_sizes, f, family)
        return f, True, details, {k: round(v * f, 1) for k, v in base_sizes.items()}, height
    f, height, details, chosen = last
    return f, True, details, chosen, height


# ---------------------------------------------------------------- pptx writing
def set_theme_font(run, kind="minor"):
    """Force a run to reference the theme font (used only for added text boxes)."""
    rPr = run._r.get_or_add_rPr()
    latin = rPr.get_or_add_latin()
    latin.set("typeface", "+mj-lt" if kind == "major" else "+mn-lt")
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
        latin.addnext(ea)
    ea.set("typeface", "+mj-ea" if kind == "major" else "+mn-ea")
    cs = rPr.find(qn("a:cs"))
    if cs is None:
        cs = etree.SubElement(rPr, qn("a:cs"))
        ea.addnext(cs)
    cs.set("typeface", "+mj-cs" if kind == "major" else "+mn-cs")


def set_theme_color(run, theme_enum):
    try:
        run.font.color.theme_color = theme_enum
    except Exception:
        pass


def set_bullet(paragraph, char="•", marL_in=0.0, indent_in=-0.22):
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("marL", str(emu(marL_in)))
    pPr.set("indent", str(emu(indent_in)))
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    buFont = etree.SubElement(pPr, qn("a:buFont"))
    buFont.set("typeface", "Arial")
    buChar = etree.SubElement(pPr, qn("a:buChar"))
    buChar.set("char", char)


def no_bullet(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    for el in pPr.findall(qn("a:buChar")):
        pPr.remove(el)
    if pPr.find(qn("a:buNone")) is None:
        buNone = etree.SubElement(pPr, qn("a:buNone"))
        pPr.append(buNone)


def clear_tf(tf):
    tf.clear()
    # clear() leaves one empty paragraph; make sure it has no stale runs
    for p in list(tf.paragraphs)[1:]:
        p._p.getparent().remove(p._p)


def fill_paragraphs(tf, paragraphs, base_sizes=None, scale=1.0, kind="minor",
                    explicit_size=False, bullet_char="•", is_textbox=False,
                    align=None):
    """Write paragraph dicts into a text frame.

    If explicit_size is False and scale == 1.0, formatting stays inherited from
    the layout/master (maximises real inheritance).
    """
    clear_tf(tf)
    first = True
    for para in paragraphs:
        text = str(para.get("text", ""))
        level = int(para.get("level", 0))
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.level = level
        if align is not None:
            p.alignment = align
        run = p.add_run()
        run.text = text
        if explicit_size and base_sizes is not None:
            base = base_sizes.get(min(level, 4), base_sizes.get(0, 18))
            run.font.size = Pt(round(base * scale, 1))
        if is_textbox:
            set_theme_font(run, kind)
            if para.get("bold"):
                run.font.bold = True
            if level == 0 and bullet_char:
                set_bullet(p, bullet_char)
            elif level > 0:
                set_bullet(p, bullet_char, marL_in=0.24 * level, indent_in=-0.22)
            else:
                no_bullet(p)
        elif para.get("bold"):
            run.font.bold = True
    return tf


def add_textbox(slide, rect_in, paragraphs, base_size=18.0, kind="minor",
                anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT, bullet_char="•",
                explicit=True, color=None, bold_all=False):
    left, top, width, height = rect_in
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    try:
        tf.auto_size = None
    except Exception:
        pass
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = anchor
    fill_paragraphs(tf, paragraphs, base_sizes={i: base_size for i in range(5)},
                    scale=1.0, kind=kind, explicit_size=explicit,
                    bullet_char=bullet_char, is_textbox=True, align=align)
    if bold_all:
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.bold = True
    if color is not None:
        for p in tf.paragraphs:
            for r in p.runs:
                set_theme_color(r, color)
    return box


def describe_slide_layout(slide):
    """Return the layout part and master part names actually used by a slide."""
    layout_part = None
    for rel in slide.part.rels.values():
        if rel.reltype.endswith("/slideLayout"):
            layout_part = str(rel.target_part.partname)
            break
    master_part = None
    if layout_part:
        for rel in slide.part.rels.values():
            if rel.reltype.endswith("/slideLayout"):
                for lrel in rel.target_part.rels.values():
                    if lrel.reltype.endswith("/slideMaster"):
                        master_part = str(lrel.target_part.partname)
                break
    return layout_part, master_part


def slide_rel_target(slide, suffix):
    for rel in slide.part.rels.values():
        if rel.reltype.endswith(suffix):
            return str(rel.target_part.partname)
    return None


def placeholder_has_explicit_xfrm(ph):
    spPr = ph._element.find(qn("p:spPr"))
    if spPr is None:
        return False
    return spPr.find(qn("a:xfrm")) is not None


def find_slide_placeholder(slide, type_name=None, idx=None):
    for ph in slide.placeholders:
        if idx is not None and ph.placeholder_format.idx == idx:
            return ph
        if type_name is not None and ph_type_name(ph) == type_name:
            return ph
    return None


def title_placeholder(slide):
    for ph in slide.placeholders:
        if ph_type_name(ph) in TITLE_TYPES:
            return ph
    return None


def content_placeholders(slide):
    out = []
    for ph in slide.placeholders:
        if ph_type_name(ph) in CONTENT_TYPES and not _is_meta(ph):
            out.append(ph)
    out.sort(key=lambda ph: (ph.left or 0, ph.top or 0))
    return out


def picture_placeholder(slide):
    for ph in slide.placeholders:
        if ph_type_name(ph) in PIC_TYPES:
            return ph
    return None


def remove_placeholder(ph):
    el = ph._element
    el.getparent().remove(el)


def clone_meta_placeholders(slide, layout):
    """Clone footer/date/slide-number placeholders from the layout so that the
    slide inherits their position and formatting. python-pptx does not clone
    them by default."""
    existing = {(ph_type_name(ph), ph.placeholder_format.idx) for ph in slide.placeholders}
    cloned = []
    for ph in layout.placeholders:
        t = ph_type_name(ph)
        if t not in ("FOOTER", "SLIDE_NUMBER"):
            continue
        if (t, ph.placeholder_format.idx) in existing:
            continue
        el = copy.deepcopy(ph._element)
        slide.shapes._spTree.append(el)
        cloned.append(t)
    return cloned


def set_slide_number(slide, number):
    ph = find_slide_placeholder(slide, "SLIDE_NUMBER")
    if ph is None:
        return False
    tf = ph.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    fld = etree.SubElement(p._p, qn("a:fld"))
    fld.set("type", "slidenum")
    fld.set("id", "{" + str(uuid.uuid5(uuid.NAMESPACE_DNS, "deckkit-slidenum")).upper() + "}")
    rPr = etree.SubElement(fld, qn("a:rPr"))
    rPr.set("lang", "en-US")
    rPr.set("sz", "1200")
    t = etree.SubElement(fld, qn("a:t"))
    t.text = str(number)
    if p._p.find(qn("a:endParaRPr")) is None:
        end = etree.SubElement(p._p, qn("a:endParaRPr"))
        end.set("lang", "en-US")
    return True


def set_footer(slide, text):
    ph = find_slide_placeholder(slide, "FOOTER")
    if ph is None:
        return False
    tf = ph.text_frame
    tf.clear()
    run = tf.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(9)
    return True


def set_core_properties(prs, title, subject, author="academic-ppt-template-adapter",
                        comments=""):
    cp = prs.core_properties
    cp.title = title
    cp.subject = subject
    cp.author = author
    cp.last_modified_by = author
    cp.comments = comments


def remove_all_slides(prs):
    sldIdLst = prs.slides._sldIdLst
    removed = 0
    for sldId in list(sldIdLst):
        rId = sldId.get(qn("r:id"))
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass
        sldIdLst.remove(sldId)
        removed += 1
    return removed


# ---------------------------------------------------------------- images
def image_px(path):
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.size
    except Exception:
        return None


def ensure_raster(path, workdir, target_px_width=1800):
    """Return a raster path usable by python-pptx. SVG/PDF are rasterised."""
    path = Path(path)
    ext = path.suffix.lower()
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"):
        return str(path), {"rasterised": False, "original": str(path)}
    outdir = Path(workdir) / "figures_raster"
    outdir.mkdir(parents=True, exist_ok=True)
    out = outdir / (path.stem + ".png")
    if ext == ".svg":
        try:
            import cairosvg
            cairosvg.svg2png(url=str(path), write_to=str(out), output_width=target_px_width)
            return str(out), {"rasterised": True, "method": "cairosvg",
                              "original": str(path), "derived": str(out)}
        except Exception as e:
            return str(path), {"rasterised": False, "error": f"svg rasterise failed: {e}",
                               "original": str(path)}
    if ext == ".pdf":
        try:
            import pymupdf as fitz
            doc = fitz.open(str(path))
            page = doc[0]
            zoom = max(1.0, target_px_width / max(1.0, page.rect.width))
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            pix.save(str(out))
            doc.close()
            return str(out), {"rasterised": True, "method": "pymupdf-page0",
                              "original": str(path), "derived": str(out)}
        except Exception as e:
            return str(path), {"rasterised": False, "error": f"pdf rasterise failed: {e}"}
    return str(path), {"rasterised": False, "error": f"unsupported image type {ext}"}


def contain_rect(img_w, img_h, box_left, box_top, box_w, box_h, pad=0.0):
    """Fit an image inside a box without changing aspect ratio; centre it."""
    if not img_w or not img_h:
        return box_left, box_top, box_w, box_h, 1.0
    avail_w = max(0.01, box_w - 2 * pad)
    avail_h = max(0.01, box_h - 2 * pad)
    scale = min(avail_w / img_w, avail_h / img_h)
    w = img_w * scale
    h = img_h * scale
    left = box_left + (box_w - w) / 2.0
    top = box_top + (box_h - h) / 2.0
    return left, top, w, h, scale


# ---------------------------------------------------------------- plan
def normalize_plan(plan, default_case_id="case"):
    """Validate + fill defaults. Returns (plan, errors, warnings)."""
    errors, warnings = [], []
    if not isinstance(plan, dict):
        return plan, ["plan must be a JSON object"], warnings
    plan.setdefault("case_id", default_case_id)
    plan.setdefault("meta", {})
    meta = plan["meta"]
    meta.setdefault("language", "en")
    meta.setdefault("min_body_pt", 14)
    meta.setdefault("min_title_pt", 22)
    meta.setdefault("footer", "")
    meta.setdefault("page_numbers", True)
    meta.setdefault("continuation_suffix", " (cont.)")
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append("plan.slides must be a non-empty list")
        return plan, errors, warnings
    roles = set(ROLE_REQUIRE)
    for i, s in enumerate(slides, start=1):
        if not isinstance(s, dict):
            errors.append(f"slide {i} is not an object")
            continue
        s.setdefault("role", "bullets")
        if s["role"] not in roles:
            warnings.append(f"slide {i}: unknown role {s['role']!r}; treated as bullets")
            s["role"] = "bullets"
        s.setdefault("title", "")
        s.setdefault("bullets", [])
        s.setdefault("notes", "")
        s.setdefault("evidence", [])
        s.setdefault("figure", None)
        s.setdefault("images", None)
        s.setdefault("columns", None)
        s.setdefault("table", None)
        s.setdefault("subtitle", "")
        if not s["title"] and s["role"] not in ("blank",):
            warnings.append(f"slide {i}: empty title")
        if s["role"] in ("bullets", "conclusion", "table", "two_col") and not (
                s["bullets"] or s["columns"] or s["table"]):
            warnings.append(f"slide {i}: no body content")
        if s["role"] == "figure" and not (s["figure"] or s["images"]):
            warnings.append(f"slide {i}: figure role without figure")
        if isinstance(s["bullets"], list):
            s["bullets"] = [b if isinstance(b, dict) else {"text": str(b)} for b in s["bullets"]]
    return plan, errors, warnings


def paragraph_dicts(items):
    out = []
    for b in items or []:
        if isinstance(b, str):
            out.append({"text": b, "level": 0})
        else:
            out.append({"text": str(b.get("text", "")), "level": int(b.get("level", 0)),
                        "bold": bool(b.get("bold", False))})
    return out


def rect_contains(inner, outer, tol=0.02):
    l, t, w, h = inner
    L, T, W, H = outer
    return (l >= L - tol and t >= T - tol and
            l + w <= L + W + tol and t + h <= T + H + tol)


def safe_rect(prs):
    return [0.35, 0.35, prs.slide_width / EMU_IN - 0.7,
            prs.slide_height / EMU_IN - 0.7]


def text_of_shape(shape):
    if not shape.has_text_frame:
        return ""
    return "\n".join(p.text for p in shape.text_frame.paragraphs)


def iter_text_shapes(slide):
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            yield shape
