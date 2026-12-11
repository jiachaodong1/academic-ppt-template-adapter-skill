---
name: academic-ppt-template-adapter
description: Build or migrate an editable academic PowerPoint from a paper/materials into a supplied .pptx template, using the template's real masters/layouts/theme, fitting text and figures without distortion, writing speaker notes and a per-slide evidence map, and verifying the PPTX-to-PDF/PNG export. Use for requests such as "make slides from this paper in this template", "apply this template to my deck", "fix overflow / fonts / figure scaling / page consistency", or "check that the PPTX and exported PDF agree".
---

# Academic PPT template adapter

Turn **paper/materials + a real .pptx template** into a deck that a researcher can
open, edit and present. The template is never imitated: every slide is created from
one of the template's own layouts, so master/layout/placeholder/theme inheritance
is real and auditable. Every claim keeps a source locator. Nothing is claimed
"rendered" until the PDF export has been checked.

## When to use

- “Build an academic talk from this paper using this template.”
- “Migrate/restyle this existing deck into the new template.”
- “These slides overflow / use the wrong fonts / stretch my figures / lose page
  numbers after export — fix and verify them.”
- “Produce speaker notes and an evidence map so a reviewer can check every slide.”

Do **not** use it to invent research content, to fabricate missing figures, or to
produce a picture-only deck that cannot be edited.

## Non-negotiables

1. **Read the actual files.** The input is `/input/case.json` + `task.md` + the
   materials. File names are not evidence; open the PPTX/PDF and inspect them.
2. **Real inheritance.** Build from `prs.slide_masters[*].slide_layouts`; never
   draw a lookalike master. Do not change `ppt/theme/themeN.xml`.
3. **No wholesale paste.** One slide = one claim (the title) + evidence bullets +
   at most one figure/table. Every bullet carries a source locator.
4. **No unreadable shrink.** Body text floor is 14 pt (configurable in
   `plan.meta.min_body_pt`); title floor 20–22 pt. If it does not fit, split into
   continuation slides or shorten the plan text — never silently squeeze.
5. **Figures keep aspect ratio.** Use “contain”, no crop unless the plan explicitly
   says `crop: "fill"`; record effective DPI; captions are verbatim from the source.
6. **No invented numbers/captions.** Every number on a slide must occur in the
   source; every figure/table caption must exist in the source index.
7. **Verify the export.** Run `render_export.py`; check page count, text presence,
   images, fonts. If LibreOffice is unavailable, say so — do not claim success.

## Inputs and outputs

| Input | What it is |
|---|---|
| `/input/case.json` | case_id, template/source references, audience/time/slide count, `output_contract` |
| `/input/task.md` | the actual task text |
| `.pptx` / `.potx` | the target template (0 or few slides, many layouts) |
| `.pdf`, `.md`, `.tex`, `.docx` | paper/materials (PDF is parsed page by page) |
| `.png/.jpg/.svg` | figure files when supplied separately; PDF figures are cropped from the page |

Outputs land in the directory passed to `--output`:

```
deck.pptx                  editable deck, built from the template layouts
deck.pdf                   real LibreOffice export
previews/slide-XX.png      page previews for inspection
result.json                status, gates, sources, uncertainties, change records
evidence_map.json / .md    per-slide claim → source locator → figure → status
audit.json / .md           structural + content + grounding gates
build_log.json             every fit/layout decision and warning
slide_manifest.json        slide ↔ plan ↔ layout ↔ figure mapping
plan.json                  the content plan actually used
source_index.json          page text, captions, figure crops
template_profile.json      masters/layouts/placeholders/theme/font availability
inputs.json                discovery + classification evidence
```

## Quickstart (agent workflow)

```bash
# The evaluator installs the Skill at /skills/weekly-skill; run from any cwd.
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"

# 0. Inspect what is actually there (do not trust labels)
python3 "$SKILL_DIR/scripts/discover_inputs.py" --input /input --out /app/work/inputs.json
python3 "$SKILL_DIR/scripts/template_introspect.py" --template TEMPLATE \
    --out /app/work/template_profile.json --md-out /app/work/template_profile.md

# 1. Index the paper: page-located text + captions + figure crops
python3 "$SKILL_DIR/scripts/source_index.py" --input /input \
    --out /app/work/source_index.json --text-out /app/work/source_text.md \
    --figures-dir /app/work/figures --case-id CASE_ID

# 2. READ source_text.md / source_index.json and write /app/work/plan.json
#    (schema below; every slide needs evidence locators). If you skip writing
#    plan.json, run_all.py auto-generates an extractive, page-located draft from
#    the index (scripts/auto_plan.py) so a deck is always produced; the draft is
#    only a starting point and should be curated.

# 3. One command: build → render → audit → evidence map → result.json
python3 "$SKILL_DIR/scripts/run_all.py" --input /input --output /app/output \
    --work /app/work --plan /app/work/plan.json --case-id CASE_ID

# 3b. If the case supplies a starting deck instead of a paper, let the tool
#     convert it to a plan first (or skip --plan entirely)
python3 "$SKILL_DIR/scripts/deck_to_plan.py" --deck STARTING.pptx \
    --out /app/work/plan.json --images-dir /app/work/deck_images --case-id CASE_ID
```

Optional environment:
`PPTX_SOFFICE=/path/to/soffice` (or a wrapper) if `soffice` is not on `PATH`.

If the case has an existing deck to adapt, pass `--starting-deck STARTING.pptx`;
`run_all.py` generates `plan.json` from it (text, bullets, notes, images, tables)
and then applies the target template to all slides.

## The content plan

`plan.json` is the only semantic artifact you author. Everything else is
deterministic. Minimum shape:

```json
{
  "case_id": "case-001",
  "meta": {
    "language": "en", "audience": "seminar", "duration_min": 12,
    "slide_count": 12, "min_body_pt": 14, "min_title_pt": 22,
    "footer": "Lab meeting · 2026-11", "page_numbers": true,
    "continuation_suffix": " (cont.)"
  },
  "slides": [
    {
      "role": "title",
      "title": "One-sentence claim, not a topic label",
      "subtitle": "Authors · venue/date",
      "takeaway": "what the audience must remember",
      "notes": "spoken explanation",
      "evidence": [{"ref": "paper p.1 abstract", "quote": "verbatim source sentence"}]
    },
    {
      "role": "bullets",
      "layout_hint": "内容 Content",
      "title": "A claim supported by the numbers below",
      "bullets": [
        {"text": "Fixed schedule: AUROC 0.71 (95% CI 0.66–0.76)", "level": 0},
        {"text": "Adaptive policy: 0.82 (0.78–0.86); p = 0.003", "level": 0}
      ],
      "takeaway": "one-line interpretation",
      "notes": "what to say, including a caveat",
      "evidence": [{"ref": "paper p.3 §3.1", "quote": "exact source phrase"}]
    },
    {
      "role": "figure",
      "title": "Claim the figure proves",
      "figure": {
        "path": "/app/work/figures/p3_Figure2.png",
        "number": "Figure 2",
        "caption": "verbatim caption from the paper",
        "ref": "paper p.3 Fig. 2"
      },
      "notes": "point at the axis/legend; state the comparison",
      "evidence": [{"ref": "paper p.3 Fig. 2", "quote": "AUROC by sampling strategy"}]
    }
  ]
}
```

Supported roles: `title`, `section`, `bullets`, `two_col` (use `columns`),
`figure` (use `figure` or `images`), `table` (use `table`), `conclusion`,
`references`, `blank`. Field detail: `references/content-plan.md`.

**Evidence rules**

- `ref` must point to a page/section/figure/table in the actual source: `p.3 §3.1`,
  `p.3 Fig. 2`, `p.2 Table 1`, or `starting deck slide 5`.
- `quote` should be a verbatim phrase; the audit reports non-verbatim quotes.
- Every number on a slide is checked against the indexed source. Put the number
  in the plan exactly as it appears (e.g. `p = 0.003`, `14 of 18`, `1,164`).
- Do not cite a page you did not read. `page_missing` is surfaced in the evidence
  map and lowers the result status.

## Layout selection, inheritance and fallbacks

- The builder scores every layout by **capability signature** (title / body count /
  picture placeholder / subtitle) and by standard layout `type` (`title`, `obj`,
  `twoObj`, `secHead`, `picTx`, ...), with bilingual name hints. It does not rely
  on English names, so localized/custom templates work.
- An explicit `layout_hint` is honoured **only if the title can fit that layout**
  at the minimum title size. Otherwise the builder records a
  `layout_override_for_title` decision and picks a layout with a usable title box.
- Missing placeholder → the builder adds a theme-font text box (or picture) in the
  layout's content area and records the substitution. Missing picture placeholder
  → picture is added and the empty body placeholder is removed so it cannot
  overlap the image.
- Footers/page numbers: inherited footer/slide-number placeholders are cloned from
  the layout (python-pptx does not clone them by default); if the template has
  none, a theme-font footer text box is added. DATE placeholders are not cloned.
- Never edit the theme. `build_log.json.theme_unchanged` must be `true`.

## Typography and fit

- Base sizes come from the layout placeholder's `lstStyle`, then the master's
  `titleStyle`/`bodyStyle`. Formatting stays **inherited** when no shrink is needed.
- Fit is estimated with real font metrics (`fc-match` + Pillow). If text does not
  fit, the size ladder steps down (`1.0 → 0.95 → ... → 0.6`) but never below
  `min_body_pt`/`min_title_pt`. Excess bullets go to continuation slides with the
  same layout and ` (cont.)`; nothing is truncated.
- Captions are never bulleted and never truncated; a long caption shrinks to 9–12 pt
  and, if still overflowing, is flagged for the author.
- Color is preserved by inheritance. Added text boxes use theme fonts
  (`+mn-lt`/`+mn-ea`) and theme colors; no hard-coded brand colors.
- Two-column slides use the layout's two body placeholders; if the template only
  has one body, the builder collapses to a single column and records it.

## Figures and tables

- Figures are **contained** in their placeholder/area: aspect ratio is preserved
  (audit fails if the delta > 1%), never stretched.
- SVG/PDF figure sources are rasterised to a temp PNG at high resolution and the
  derivative is recorded; the original path stays in the log.
- Effective DPI is computed from pixels and display inches; <120 dpi is a warning,
  <100 dpi is escalated.
- Captions use the source's own number and caption; the audit cross-checks them
  against `source_index.json` captions and checks numbering order.
- Tables are native editable tables (not images), theme-colored header, font
  shrinks to 9 pt minimum; the table caption sits below the table.

## Verification gates (all must pass)

`run_all.py` writes `result.json` with these gates:

| Gate | What it proves |
|---|---|
| `package` | deck opens, slide size/count match the template |
| `theme_preserved` | theme XML hashes unchanged; contrast recorded |
| `layout_inheritance` | every slide uses a template layout part; every slide placeholder maps to a layout placeholder |
| `text_fit` | no estimated text overflow; no content outside the slide |
| `readability` | every effective type size is at/above the floor: body ≥ `min_body_pt`, titles ≥ `min_title_pt`, captions/footers ≥ 9 pt (no "shrink until it fits") |
| `no_overlap` | title/body/picture/caption do not overlap |
| `content_coverage` | title/body/notes/evidence present on every slide |
| `figure_integrity` | aspect ratio, crop=0, DPI, caption text/count/sequence |
| `batch_consistency` | footer/page numbers/title geometry across all slides |
| `grounding` | every number appears in the source; evidence pages exist |
| `export_render` | PDF page count/geometry/text/images match the PPTX |

Result status is `success` only when all gates pass with no unresolved warnings;
otherwise `partial` (artifacts exist; reasons listed) or `failed`. Never upgrade a
`partial` to `success` by deleting a warning.

## Error handling

| Situation | Action |
|---|---|
| No template found | Stop; ask for a `.pptx` template. Do not invent a master. |
| Template has only a blank layout | Use blank + theme-font text boxes; record `fallback_blank` and lower status. |
| Placeholder missing | Add a theme text box/picture in the content area; record the substitution. |
| Layout has a bottom/narrow title box | Pick a top-title layout if the title fits; otherwise record `layout_override_for_title`. |
| Text still overflows at the floor | Split into continuation slides; if a single paragraph is too long, flag it for the author instead of truncating. Never lower the size below the floor: `readability` would fail. |
| No plan authored by the agent | `run_all.py` calls `auto_plan.py`: an extractive, page-located draft (verbatim sentences only). It is labelled `plan.meta.source_kind=auto_draft` and flagged as uncertain; review before presenting. |
| Theme font missing | Keep the theme font in the PPTX; export will substitute. Record the substitution in `render_report.json`; never silently swap fonts in the deck. |
| Figure source missing/corrupt | Do not invent a placeholder image; record the error and continue with the rest. |
| PDF/PNG export fails | Keep the PPTX, set `render_report.status=failed`, list the command/stderr; result becomes `partial`. |
| Scanned PDF / no text layer | OCR it with the provided OCR tool (or any OCR) and save the text as a `.md`/`.txt` source; the indexer will use it. Never invent text from the image. |
| No source index | Grounding is `warn`, not fake `pass`; evidence map marks locators unverified. |
| Starting deck has no captions/numbers | `deck_to_plan.py` records uncertainties; do not fabricate captions. |

## Evidence map and result

`evidence_map.md` is the reviewer-facing table: slide → claim → layout → source
locator (quote + status) → figure → status. `result.json` carries `case_id`,
status, inputs, outputs, deck structure, gates, sources with hashes, uncertainties,
change records, artifacts and any `output_contract` fields from `case.json`
(copied under `output_contract_source`, and merged when not conflicting).

## Limits (state these to the user)

- Text fitting is metric-based, not a full PowerPoint line-break engine; the audit
  uses a safety margin and re-checks the rendered PDF where text is extractable.
- Font substitution in the export depends on the machine; the deck keeps theme
  fonts, the PDF reflects installed fonts and is reported.
- Figures cropped from a PDF are raster crops at 300 dpi; vector originals are
  preferable when supplied.
- The Skill cannot certify scientific correctness, only source-located consistency
  and format/inheritance integrity.
- Public repository: https://github.com/jiachaodong1/academic-ppt-template-adapter-skill
  (see GITHUB_URL.txt); the skill, scripts, schema, tests and synthetic example
  are self-contained in this package.

## Reference files

- `references/content-plan.md` — full plan schema, claim design, worked example.
- `references/layout-and-theme.md` — inheritance model, matching, fallbacks.
- `references/typography-and-fit.md` — size ladder, pagination, captions.
- `references/figures-and-tables.md` — scaling, DPI, extraction, numbering.
- `references/verification-and-troubleshooting.md` — gates, logs, failure recovery.
- `references/output-contract.md` — `result.json` fields and status semantics.
- `examples/` — a **synthetic self-test** (template+paper generated by
  `examples/selftest.py`), its plan, evidence map, audit and SVG page previews.
  Labelled “example”; it is not a formal case result.
