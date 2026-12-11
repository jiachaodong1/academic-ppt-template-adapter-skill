#!/usr/bin/env python3
"""Draft a complete, source-located content plan from the indexed source.

This is the deterministic fallback used when an agent has not authored a plan
and the case has no starting deck. It is deliberately extractive: every bullet
is a verbatim sentence (or a verbatim span of one) from the indexed source and
every slide carries the page/section locator, so nothing is invented. Figures
and tables come from the index captions and extracted image paths.

The draft is a starting point for the agent: review it against the paper,
merge/split slides, rewrite titles as claims and add speaker notes. Re-running
the pipeline with an edited plan changes nothing else.

Usage:
  python3 auto_plan.py --input /input --source-index work/source_index.json \
      --out work/plan.json [--case-id ID] [--max-slides 12]
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import deckkit as dk

HEAD_WORDS = (r"abstract|introduction|related work|background|motivation|"
              r"materials? and methods?|methods?|methodology|study design|"
              r"experimental setup|results?|findings|discussion|limitations?|"
              r"conclusions?|future work|references|acknowledg")
HEAD_RE = re.compile(
    r"^\s*(?:(?P<num>\d+(?:\.\d+)*)[.)]?\s+)?"
    r"(?P<name>" + HEAD_WORDS + r")\b[^\n]{0,90}$", re.IGNORECASE)
NUM_HEAD_RE = re.compile(r"^\s*(?P<num>\d+(?:\.\d+)*)[.)]?\s+(?P<name>[A-Z][^\n]{0,80})$")
CN_WORDS = (r"摘要|引言|前言|背景|相关工作|研究背景|材料与方法|方法|实验设计|"
            r"结果与分析|结果|讨论|局限性|局限|结论与展望|结论|展望|"
            r"参考文献|致谢")
CN_HEAD_RE = re.compile(
    r"^\s*(?:(?P<num>\d+(?:\.\d+)*)[.)、．]?\s*)?"
    r"(?P<name>" + CN_WORDS + r")(?P<rest>[^\n]*)$")
MD_RE = re.compile(r"^(#{1,6})\s*(.+?)\s*#*\s*$")
SENT_SPLIT = re.compile(r"(?<=[。！？])|(?<=[.!?])\s+|\n+")
SKIP_SECTIONS = re.compile(
    r"^(references|acknowledg|funding|conflict|supplement|参考文献|致谢|基金|利益冲突)", re.I)
NUM_RE = re.compile(r"\d")


def norm(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def sentences(text: str):
    out = []
    for raw in SENT_SPLIT.split(text or ""):
        s = norm(raw)
        if not s:
            continue
        if len(s) < 20:
            continue
        out.append(s)
    return out


def find_quote_page(primary, quote):
    """Page number where a verbatim quote actually occurs (None if not found)."""
    nq = norm(quote)
    if not nq:
        return None
    pages = primary.get("pages") or []
    for pg in pages:
        if nq in norm(pg.get("text", "")):
            return int(pg.get("page", 0))
    frag = nq[: max(40, int(len(nq) * 0.7))]
    for pg in pages:
        if frag in norm(pg.get("text", "")):
            return int(pg.get("page", 0))
    return None


def trim(s: str, limit: int = 240) -> str:
    s = norm(s)
    if len(s) <= limit:
        return s
    cut = s[:limit]
    # prefer a clause boundary
    for sep in ("; ", ", ", " — ", " - ", " "):
        i = cut.rfind(sep)
        if i > limit * 0.55:
            return cut[:i].rstrip(" ,;:")
    return cut.rstrip(" ,;:")


def match_heading(raw: str, first_h1: bool):
    """Return (heading, rest, is_title) for a heading-like line, else None.

    Handles plain text ("1 Introduction"), Markdown ("## 2 Methods") and
    Chinese section headings ("2 方法 我们监测了..."). The document's first
    level-1 Markdown line is treated as the paper title, not a section.
    """
    line = raw.strip()
    if not line:
        return None
    md = MD_RE.match(line)
    if md:
        body = md.group(2).strip()
        if len(md.group(1)) == 1 and first_h1 and not (
                HEAD_RE.match(body) or NUM_HEAD_RE.match(body) or CN_HEAD_RE.match(body)):
            return (body, "", True)
        line = body
    if len(line) > 130:
        return None
    m = CN_HEAD_RE.match(line)
    if m:
        name = m.group("name")
        rest = (m.group("rest") or "").lstrip("：: .、．)）")
        return (name, rest, False)
    m = HEAD_RE.match(line) or NUM_HEAD_RE.match(line)
    if m and (not line.endswith(".") or re.match(r"^\s*\d", line)):
        name = line
        rest = ""
        # "2.1 Study design. We monitored ..." -> heading + body on one line
        if len(name) > 40 and ". " in name:
            head, tail = name.split(". ", 1)
            if len(head) <= 40:
                name, rest = head + ".", tail
        return (name, rest, False)
    return None


def page_sections(source):
    """Return [(page, heading, body_text)] in reading order."""
    sections = []
    current = None
    first_h1 = True
    for pg in source.get("pages", []):
        pno = int(pg.get("page", 0))
        text = pg.get("text", "") or ""
        for line in text.splitlines():
            raw = line.strip()
            if not raw:
                continue
            hit = match_heading(raw, first_h1)
            if hit:
                name, rest, is_title = hit
                first_h1 = False
                if is_title:
                    continue
                if SKIP_SECTIONS.match(name):
                    name = ""
                if name:
                    if current:
                        sections.append(current)
                    current = {"page": pno, "heading": norm(name.rstrip(".")),
                               "lines": []}
                    if rest:
                        current["lines"].append(rest)
                    continue
            if current is None:
                current = {"page": pno,
                           "heading": "Abstract" if pno == 1 else f"Page {pno}",
                           "lines": []}
            current["lines"].append(raw)
    if current:
        sections.append(current)
    for s in sections:
        s["text"] = norm("\n".join(s.pop("lines")))
    # merge consecutive parts with the same heading (page-split sections)
    merged = []
    for s in sections:
        if merged and merged[-1]["heading"].lower() == s["heading"].lower():
            merged[-1]["text"] = norm(merged[-1]["text"] + " " + s["text"])
        else:
            merged.append(s)
    return [s for s in merged if s.get("text")]


AFFIL_RE = re.compile(
    r"(?i)\b(university|universit[äé]t|institute|institut|department|laborator|"
    r"corresponding author|e-?mail|orcid|@)\b|大学|学院|研究所|研究院|"
    r"通讯作者|通信作者|邮箱")


def pick_bullets(text, want=4):
    sents = sentences(text)
    if not sents:
        return []
    # rank: numbers/claims first, keep reading order within a rank band
    scored = []
    for i, s in enumerate(sents):
        words = s.split()
        cjk = len(re.findall(r"[\u4e00-\u9fff]", s))
        # CJK sentences have no spaces; count characters instead of words
        if len(words) < 6 and cjk < 12:
            continue
        # author/affiliation lines are never slide bullets
        if AFFIL_RE.search(s) and not NUM_RE.search(s):
            continue
        if re.match(r"^[A-Z][\w.'-]+(?:, [A-Z][\w.'-]+){1,}(?: and [A-Z][\w.'-]+)?\s*[—–-]", s):
            continue
        score = 0
        if NUM_RE.search(s):
            score += 2
        if re.search(r"(we|our|this study|results?|showed?|found?|increase|decrease|"
                     r"improve|p =|p<|ci|auc|accuracy|percentage|%|表|图)", s, re.I):
            score += 1
        if 40 <= len(s) <= 220:
            score += 1
        scored.append((score, i, s))
    scored.sort(key=lambda x: (-x[0], x[1]))
    picked = sorted(scored[:want], key=lambda x: x[1])
    return [trim(s) for _, _, s in picked]


def parse_pipe_table(text):
    """Parse the first pipe/multi-space table in a page's text; best effort."""
    rows = []
    for line in (text or "").splitlines():
        line = line.strip()
        if line.count("|") >= 2:
            cells = [c.strip() for c in line.strip("|").split("|")]
            if len(cells) >= 2 and any(cells):
                rows.append(cells)
    if len(rows) >= 3:
        width = max(len(r) for r in rows)
        rows = [r + [""] * (width - len(r)) for r in rows]
        return {"headers": rows[0], "rows": rows[1:7],
                "caption": "", "font_pt": 12, "min_font_pt": 9}
    return None


def build_plan(case_json, source_index, case_id, max_slides):
    sources = source_index.get("sources") or []
    primary = None
    for s in sources:
        if s.get("pages"):
            primary = s
            break
    primary = primary or (sources[0] if sources else {})
    meta_md = primary.get("metadata") or {}
    sections = page_sections(primary)
    captions = primary.get("captions") or []
    figures = primary.get("figures") or []

    case = case_json or {}
    title = (case.get("title") or case.get("paper_title") or meta_md.get("title")
             or (sections[0]["heading"] if sections else "") or "Academic presentation")
    authors = case.get("authors") or meta_md.get("author") or ""
    venue = case.get("venue") or case.get("event") or ""
    lang = str(case.get("language") or case.get("lang") or "").lower()
    if lang not in ("zh", "en"):
        full = primary.get("full_text", "") or ""
        cjk = len(re.findall(r"[一-鿿]", full))
        lang = "zh" if cjk > max(20, len(full) * 0.02) else "en"
    try:
        max_slides = int(case.get("slide_count") or case.get("max_slides")
                         or case.get("slide_limit") or max_slides)
    except (TypeError, ValueError):
        pass
    max_slides = max(5, min(int(max_slides), 60))

    slides = []
    subtitle = " · ".join(x for x in (norm(authors), norm(venue)) if x)
    first = sections[0] if sections else {"page": 1, "heading": "", "text": ""}
    slides.append({
        "role": "title",
        "title": norm(title)[:140],
        "subtitle": subtitle,
        "takeaway": trim(first.get("text", ""), 180) if first.get("text") else title,
        "notes": (f"Open with the paper's own framing on p.{first.get('page', 1)}. "
                  "State the question, why it matters and what the audience will see."),
        "evidence": [{"ref": f"p.{first.get('page', 1)} {first.get('heading', '')}".strip(),
                      "quote": trim(first.get("text", ""), 160) if first.get("text") else ""}],
    })

    # content sections, leaving room for figures, a table and a closing slide
    budget = max_slides - 1
    fig_slides = []
    for fig in figures[: min(3, max(0, budget // 3))]:
        cap = norm(fig.get("caption") or "")
        if not cap:
            continue
        num = norm(fig.get("number") or "Figure")
        short = re.sub(r"^(" + re.escape(num) + r")[.:：]?\s*", "", cap)
        fig_slides.append({
            "role": "figure",
            "title": trim(short or cap, 120),
            "figure": {"path": fig.get("path", ""), "number": num,
                       "caption": cap, "ref": f"p.{fig.get('page', '')} {num}".strip()},
            "takeaway": trim(cap, 160),
            "notes": f"Point at the axes and legend; state what {num} shows and its caveat.",
            "evidence": [{"ref": f"p.{fig.get('page', '')} {num}".strip(), "quote": cap}],
        })

    # table slide candidate: first parsed pipe table with a caption
    table_slide = None
    table_caps = [c for c in captions if c.get("kind") == "table"]
    if table_caps:
        cap = table_caps[0]
        tbl = None
        for pg in primary.get("pages", []):
            if int(pg.get("page", 0)) == int(cap.get("page", -1)):
                tbl = parse_pipe_table(pg.get("text", ""))
                break
        if tbl:
            tbl["caption"] = norm(cap.get("text") or "")
            table_slide = {
                "role": "table",
                "title": trim(re.sub(r"^(Table\s*\d+)[.:：]?\s*", "", tbl["caption"]) or
                              tbl["caption"], 110),
                "table": tbl,
                "takeaway": tbl["caption"],
                "notes": "Walk through the comparison row by row; give the source page.",
                "evidence": [{"ref": f"p.{cap.get('page', '')} {cap.get('number', 'Table')}".strip(),
                              "quote": norm(cap.get("text") or "")}],
            }

    reserve_closing = 1 if sections else 0
    content_budget = max(1, budget - len(fig_slides)
                         - (1 if table_slide else 0) - reserve_closing)
    closing_re = re.compile(r"conclusion|summary|outlook|结论|总结|结语", re.I)
    picked_sections = [s for s in sections[: content_budget + 3]
                       if not SKIP_SECTIONS.match(s.get("heading", ""))
                       and not closing_re.search(s.get("heading", ""))]
    body_sections = picked_sections[:content_budget]
    content_slides = []
    for sec in body_sections:
        bullets = pick_bullets(sec.get("text", ""), want=4)
        if not bullets:
            continue
        ev = [{"ref": f"p.{find_quote_page(primary, b) or sec.get('page', 1)} "
                      f"{sec.get('heading', '')}".strip(),
               "quote": trim(b, 150)} for b in bullets[:3]]
        content_slides.append({
            "role": "bullets",
            "title": trim(sec.get("heading") or "Key point", 90),
            "bullets": [{"text": b, "level": 0} for b in bullets],
            "takeaway": trim(bullets[0], 180),
            "notes": f"Source: p.{sec.get('page', '')} {sec.get('heading', '')}. "
                     "Read the numbers exactly as shown; flag uncertainty if the paper does.",
            "evidence": ev,
        })

    # closing slide: last conclusion-like section, else the last body section
    closing = None
    strong = re.compile(r"conclusion|summary|outlook|结论|总结|结语", re.I)
    weak = re.compile(r"discussion|limitations?|讨论|局限", re.I)
    for pattern in (strong, weak):
        for sec in reversed(sections):
            if SKIP_SECTIONS.match(sec.get("heading", "")):
                continue
            if pattern.search(sec.get("heading", "")):
                closing = sec
                break
        if closing is not None:
            break
    if closing is None and body_sections:
        closing = body_sections[-1]
    closing_slide = None
    if closing is not None:
        bullets = pick_bullets(closing.get("text", ""), want=3)
        if bullets:
            closing_slide = {
                "role": "conclusion",
                "title": trim(closing.get("heading") or "Conclusions", 90),
                "bullets": [{"text": b, "level": 0} for b in bullets],
                "takeaway": trim(bullets[0], 180),
                "notes": "Close on the paper's own conclusion and one limitation; do not overclaim.",
                "evidence": [{"ref": f"p.{find_quote_page(primary, bullets[0]) or closing.get('page', '')} "
                                      f"{closing.get('heading', '')}".strip(),
                              "quote": trim(bullets[0], 150)}],
            }

    # assemble: title -> first content -> figures -> remaining content -> table -> closing
    content_slides = content_slides[:max(1, budget - len(fig_slides)
                                         - (1 if table_slide else 0)
                                         - (1 if closing_slide else 0))]
    if fig_slides:
        at = min(len(content_slides), 1)
        content_slides[at:at] = fig_slides
    if table_slide:
        content_slides.append(table_slide)
    if closing_slide:
        content_slides.append(closing_slide)
    slides.extend(content_slides)
    slides = slides[:max_slides]
    footer = norm(venue) or norm(title)[:60]
    plan = {
        "case_id": case_id,
        "title": norm(title)[:140],
        "meta": {
            "source_kind": "auto_draft",
            "language": lang,
            "audience": case.get("audience") or "",
            "duration_min": case.get("duration_min") or case.get("time_minutes") or "",
            "slide_count": len(slides),
            "min_body_pt": 14,
            "min_title_pt": 22,
            "continuation_suffix": " (cont.)",
            "footer": footer,
            "page_numbers": True,
            "warning": "auto-generated extractive draft from the indexed source; "
                       "review claims, numbers, figure captions and notes against "
                       "the paper before presenting",
        },
        "slides": slides,
        "uncertainties": [{"issue": "plan.auto_draft",
                           "detail": "titles are section headings and bullets are "
                                     "verbatim source sentences; an agent should curate "
                                     "them into claims and verify every number"}],
    }
    return plan


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--inputs", default=None, help="inputs.json from discover_inputs.py")
    ap.add_argument("--source-index", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--case-id", default=None)
    ap.add_argument("--max-slides", type=int, default=12)
    args = ap.parse_args()
    case_json = {}
    inputs_path = Path(args.inputs) if args.inputs else Path(args.input) / "case.json"
    if inputs_path.exists():
        try:
            blob = json.loads(inputs_path.read_text(encoding="utf-8"))
            case_json = blob.get("case_json") or blob
        except Exception:
            case_json = {}
    si = dk.jload(args.source_index, {}) or {}
    case_id = (args.case_id or si.get("case_id")
               or case_json.get("case_id") or case_json.get("id") or "case")
    plan = build_plan(case_json, si, case_id, args.max_slides)
    dk.jdump(args.out, plan)
    n = len(plan["slides"])
    kinds = {}
    for s in plan["slides"]:
        kinds[s["role"]] = kinds.get(s["role"], 0) + 1
    print(f"auto plan: {n} slides -> {args.out} ({kinds})")
    if n < 3:
        print("warning: very few sections found; pass a hand-written plan for a "
              "better deck", file=sys.stderr)


if __name__ == "__main__":
    main()
