# Verification, reruns and failure recovery

## One command

The Skill is installed at `/skills/weekly-skill`; commands below assume
`SKILL_DIR` points there (run from any cwd):

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
python3 "$SKILL_DIR/scripts/run_all.py" --input /input --output /app/output --work /app/work \
    --plan /app/work/plan.json --case-id <case_id>
```

It runs discovery → template profile → source index → build → render → audit →
evidence map → `result.json`, and records every command, return code and stderr in
`result.json.steps`.

`PPTX_SOFFICE` may point at a wrapper if `soffice` is not on `PATH`:
`PPTX_SOFFICE=/usr/local/bin/office-render python3 "$SKILL_DIR/scripts/run_all.py" ...`

## Gates and how to fix them

| Gate | Failure signal | Fix |
|---|---|---|
| `package` | slide count/geometry mismatch | rerun build; ensure the template was not replaced |
| `theme_preserved` | theme hash changed | do not edit `themeN.xml`; rebuild from the original template |
| `layout_inheritance` | slide layout part not in template; missing placeholder idx | check that the build loaded the supplied template; inspect `template_profile.json` |
| `text_fit` | `overflow_count > 0` | shorten the plan bullet, reduce `min_body_pt` only with justification, or split the slide |
| `no_overlap` | picture/caption/text overlap | remove the empty placeholder before adding the picture (already done for figure slides); check for custom template shapes |
| `content_coverage` | empty title/body/notes/evidence | fill the plan; evidence is required for every slide |
| `figure_integrity` | aspect delta/crop/picture count/caption mismatch | use the original figure; recompute the crop from the source caption; fix the plan caption |
| `batch_consistency` | footer/page number/title geometry | use the template's footer/slide-number placeholders; do not move title placeholders |
| `grounding` | number not in source; page missing; quote not verbatim | correct the plan; if the source truly lacks it, mark the uncertainty instead of stating it |
| `export_render` | page count/geometry/text/image/font issues | read `render_report.json.issues`; font substitution is a warning, missing text/image is an error |

## Render report

`render_report.json` contains:

- conversion command, `soffice_source`, return code, stderr tail;
- `page_count` vs `expected_pages`, `page_size_pt`, slide size;
- per slide: expected text chunks, missing chunks with token overlap, pictures
  found with bbox/px/effective dpi, fonts, preview path;
- `fonts`, `theme_fonts`, `substitutions` (theme font not present in the PDF);
- `issues[]` with severity; `status` is `ok` only if no errors.

If LibreOffice/Impress is absent, `status=failed`, the PPTX is kept and
`result.json.limitations` says the deck is not export-verified. The audit
`export_render` gate becomes `warn` (not `pass`).

## Reruns and partial results

- Builds are deterministic given the same template/plan; `build_log.json` and
  `slide_manifest.json` are regenerated each run.
- If a step fails, earlier artifacts stay on disk; `result.json` lists the
  return code and stderr tail for each step. Do not delete the failed artifacts —
  they are the reproduction evidence.
- To retry only the export: run `render_export.py` again; to retry the audit:
  `audit_deck.py` with the existing manifest/build log.
- A `partial` result is valid if it names its limits (e.g. export unavailable,
  font substituted, quote unverified). Never relabel it `success`.

## Manual verification checklist for a human

1. Open `deck.pptx` in PowerPoint/LibreOffice Impress; confirm the layout names in
   the slide master match `template_profile.json`.
2. Right-click a slide → Layout: the assigned layout is one from the template.
3. `deck.pdf` page count equals slide count; fonts in PDF properties are the
   theme fonts or listed substitutes.
4. `evidence_map.md`: every slide has a locator; every quote status is `located`.
5. `audit.md`: all gates pass or every warning is explained.

## Reproduction commands

```bash
# inspect a template
python3 "$SKILL_DIR/scripts/template_introspect.py" --template t.pptx --out work/template_profile.json

# index a paper
python3 "$SKILL_DIR/scripts/source_index.py" --sources paper.pdf --out work/source_index.json \
    --text-out work/source_text.md --figures-dir work/figures

# rebuild only
python3 "$SKILL_DIR/scripts/build_deck.py" --template t.pptx --plan work/plan.json \
    --output out/deck.pptx --work work --manifest work/slide_manifest.json \
    --log work/build_log.json

# export only
PPTX_SOFFICE=soffice python3 "$SKILL_DIR/scripts/render_export.py" --pptx out/deck.pptx \
    --outdir out --work work --plan work/plan.json --out work/render_report.json

# audit only
python3 "$SKILL_DIR/scripts/audit_deck.py" --pptx out/deck.pptx --template t.pptx \
    --plan work/plan.json --manifest work/slide_manifest.json \
    --build-log work/build_log.json --source-index work/source_index.json \
    --render-report work/render_report.json --out work/audit.json \
    --md-out work/audit.md --work work
```
