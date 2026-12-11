# academic-ppt-template-adapter

A text-only Agent Skill that turns a paper/materials plus a real `.pptx`
template (or an existing starting deck) into an editable academic presentation
that inherits the template's master, layouts, theme fonts and theme colours —
then verifies the PPTX-to-PDF export and records a per-slide evidence map.

## One-command use

```bash
python3 scripts/run_all.py --input /input --output /app/output --work /app/work \
    --case-id CASE_ID
```

`run_all.py` runs discovery → template profile → source index → plan → build →
LibreOffice PDF/PNG export → audit → evidence map → `result.json`.

If the case supplies a starting deck, it is converted to a plan automatically
(`deck_to_plan.py`) and every slide is re-applied to the target template.
If no plan is authored for a paper case, `auto_plan.py` writes a deterministic,
source-located extractive draft (verbatim sentences only, labelled
`plan.meta.source_kind=auto_draft`); the agent should curate it and re-run.

## Inputs / outputs

Inputs: `/input/case.json`, `/input/task.md`, the `.pptx/.potx` template, and the
paper/materials (`.pdf`, `.md`, `.txt`, `.tex`, `.docx`, `.csv`) or a starting
deck. Outputs: `deck.pptx`, `deck.pdf`, `previews/slide-XX.png`, `result.json`,
`evidence_map.json/.md`, `audit.json/.md`, `build_log.json`,
`slide_manifest.json`, `plan.json`, `source_index.json`, `template_profile.json`,
`inputs.json`.

## Gates (audit)

`package`, `theme_preserved`, `layout_inheritance`, `text_fit`, `no_overlap`,
`content_coverage`, `figure_integrity`, `readability`, `batch_consistency`,
`grounding`, `export_render`.

- **theme_preserved**: theme XML hashes unchanged; slide size equals the template.
- **layout_inheritance**: every slide uses a template layout part and its
  placeholders map to layout placeholders.
- **text_fit**: metric-estimated text height ≤ box height; nothing outside the slide.
- **readability**: effective sizes never below `plan.meta.min_body_pt` (default
  14 pt), `min_title_pt` (default 22 pt), or 9 pt for captions/footers — the
  explicit "do not shrink until it fits" check.
- **batch_consistency**: footer, page number and title geometry across all slides.
- **export_render**: exported PDF page count/size/text/images must agree with the
  PPTX; font substitutions and renderer failures are recorded, never hidden.

`result.json.status` is `success` only when the gates pass without unresolved
warnings; otherwise `partial` (artifacts kept, reasons listed) or `failed`.

## Dependencies

Python 3.10+ with `python-pptx`, `lxml`, `Pillow`, `PyMuPDF`; `cairosvg` optional
for SVG figure sources. LibreOffice Impress (`soffice`) is required for export
verification; set `PPTX_SOFFICE` to a wrapper if needed. If the renderer is
missing the PPTX is still written and the result is honestly `partial`.

See `SKILL.md` for the full workflow, plan schema, fallbacks, error handling and
limits; `references/` covers content planning, layout/theme matching,
typography/fit, figures/tables, verification and the output contract.

## Self-test

```bash
python3 tests/run_selftest.py
```

Generates a synthetic template (python-pptx built-in master/layouts), a small
Markdown paper and a case, runs the pipeline, and checks package limits,
frontmatter, syntax, exit status, deck presence, slide count, non-failing gates,
the readability gate and the evidence map. The fixture is synthetic and is not a
formal case result.
