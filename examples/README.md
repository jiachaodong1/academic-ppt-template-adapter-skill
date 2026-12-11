# EXAMPLE ONLY — synthetic self-test, not a formal case result

These files demonstrate the interface and the shape of the deliverables. They were
produced by running the Skill on a **synthetic** template (16:9, custom theme,
localized layout names) and a **synthetic** 3-page paper written for the test. The
paper's numbers, authors and venue are fictional; do not cite them.

| File | What it shows |
|---|---|
| `selftest_case.json` | a case input in the shape `/input/case.json` can take |
| `selftest_plan.json` | a complete content plan (10 slides, evidence locators) |
| `selftest_result.json` | `result.json` (status `partial` only because the test machine lacks the theme's declared CJK font; all 10 gates pass) |
| `selftest_evidence_map.md` | per-slide evidence table produced by `make_evidence.py` |
| `selftest_audit.md` | gate summary produced by `audit_deck.py` |
| `previews/slide-01.svg`, `previews/slide-06.svg`, `previews/slide-08.svg` | real rendered pages (cover, figure, table) converted from the verified PDF (text SVG, no binary) |

## Invocation used

```bash
python3 scripts/run_all.py \
  --input  examples/selftest_case_input \
  --output out/selftest \
  --work   work/selftest \
  --plan   examples/selftest_plan.json \
  --case-id selftest-001
```

The synthetic template and paper are generated for the self-test and are not
shipped as binaries (the submission package is text-only). To run on a real case,
point `--input` at `/input` and author a plan from `source_text.md`; see
`references/content-plan.md`.

## Result summary (example)

- 10 slides, all built from the synthetic template's own layouts;
- theme hash unchanged; every slide placeholder maps to a layout placeholder;
- 0 audit errors; all 10 gates pass;
- export verified by LibreOffice: 10 PDF pages, text and figures present;
- 1 warning: the template declares `Noto Sans CJK SC`, which is not installed on
  the test machine, so the PDF substitutes `DejaVu Sans`; the PPTX keeps the theme
  font, and the substitution is recorded in `render_report.json`.

The `partial` status in `selftest_result.json` is deliberate: a missing theme font
is a real export limitation and must not be reported as `success`.

The refreshed `selftest_*` files and three SVG previews were produced by the
current pipeline (auto_plan draft) on the synthetic paper + template; they are
synthetic examples, not formal case results.
