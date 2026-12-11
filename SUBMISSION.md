# 学术 PPT 模板与格式适配 — Submission

**Skill:** `academic-ppt-template-adapter` (`SKILL.md` at the package root)

## 好任务 (the real problem)

Academic talks are not “a deck that looks like a template”. They must preserve the
template's master/layout/theme inheritance, fit dense paper content without
unreadable shrinking, keep figures undistorted and correctly numbered, and survive
export to PDF with the same text, fonts and images. The usual agent failure is
cosmetic: paste the paper into a default deck, shrink text to 8 pt, stretch
figures, fix only the first three slides, and never check the PDF. Reviewers then
cannot tell which sentence came from which page, and a single bad layout breaks
the whole deck.

## 好作品 (what was built and how to use it)

The Skill is a deterministic template-adaptation pipeline plus an agent workflow:

1. **Discovery** (`discover_inputs.py`) opens the actual files and classifies
   template vs starting deck from slide/layout/text evidence, not names.
2. **Template profile** (`template_introspect.py`) records masters, layouts,
   placeholder geometry, theme fonts/colors, contrast and font availability.
3. **Source index** (`source_index.py`) extracts page-located text,
   figure/table captions, and 300-dpi crops of actual PDF figures (bitmap or
   vector bbox), plus a `source_text.md` for the agent.
4. **Plan** (`references/content-plan.md`) is the only semantic input: claim
   titles, evidence bullets with page locators, figures/tables, notes. If the
   agent authors no plan, `auto_plan.py` writes an extractive, page-located
   draft (verbatim source sentences only, labelled `auto_draft`); an existing
   starting deck is converted slide-by-slide by `deck_to_plan.py`.
5. **Build** (`build_deck.py`) creates every slide from a template layout chosen
   by capability signature (title/body/picture counts + standard layout type +
   bilingual names), preserves theme fonts by leaving placeholder text inherited,
   fits text with real font metrics and a documented size ladder (14 pt body floor,
   continuation slides instead of squeezing), contains figures with crop=0 and
   aspect-ratio preservation, and fills inherited footer/slide-number placeholders.
6. **Export and verify** (`render_export.py`) converts with LibreOffice and checks
   page count/geometry, text presence, images with effective DPI, fonts and
   substitutions; writes PNG previews.
7. **Audit and evidence** (`audit_deck.py`, `make_evidence.py`) produce eleven
   gates and a per-slide evidence map; `run_all.py` assembles `result.json` with
   sources, hashes, uncertainties and change records. The `readability` gate
   checks every effective type size against the plan floors (body ≥ 14 pt, title
   ≥ 22 pt, auxiliary ≥ 9 pt), so "shrink until it fits" cannot pass.

Inputs: `/input/case.json` + `task.md` + template + paper/materials (or a starting
deck). Outputs: `deck.pptx`, `deck.pdf`, `previews/`, `result.json`,
`evidence_map.json/.md`, `audit.json/.md`, `build_log.json`, `slide_manifest.json`,
`source_index.json`, `template_profile.json`.

Minimal invocation (the plan is optional; auto_plan builds a draft):

```bash
python3 scripts/run_all.py --input /input --output /app/output --work /app/work \
    --case-id <case_id>
```

The starting-deck path (`--starting-deck old.pptx`) converts all slides (text,
bullets, notes, images, tables) to a plan and re-applies the target template —
not just the cover and first three pages.

## 好效果 (evidence, honestly bounded)

Run `python3 tests/run_selftest.py`: it generates a synthetic template + Markdown
paper, exercises the no-plan path end to end and checks the package contract,
syntax, pipeline exit code, deck presence, slide count, non-failing gates, the
`readability` gate and the evidence map (13/13 checks pass in this environment;
the result is honestly `partial` because of recorded font substitutions).

A second **synthetic self-test** (16:9 custom template with localized layout
names + 3-page synthetic paper with two figures and a table; all data fictional)
is included under `examples/`:

- 10/10 slides built from the template's own layouts; theme XML hash unchanged;
- every slide placeholder maps to a layout placeholder (real inheritance);
- audit: **0 errors, all 10 gates pass**, 1 warning (the template declares
  `Noto Sans CJK SC`, absent on the test machine; the PPTX keeps the theme font and
  the PDF substitution is recorded);
- LibreOffice export verified: 10/10 pages, all expected text chunks and figures
  present, no text outside the page;
- a second self-test converted an existing 10-slide deck through
  `deck_to_plan.py` into the same template and passed the structural gates;
- a third stress test used a reduced **4:3 template with only 5 layouts**
  (Title Slide, Title and Content, Two Content, Title Only, Blank — no picture
  layout): the same 10-slide plan rebuilt with signature fallbacks and passed all
  gates (0 errors; 3 warnings: missing Calibri, accent contrast 4.03).

No benchmark, whiteboard, or base-agent comparison is claimed: the organizer's
three fixed cases were not available in this environment, so no official score or
comparative win is asserted. The self-test is explicitly labelled an example in
`examples/README.md`.

## Repository link

Public repository: see `GITHUB_URL.txt` at the package root (created for this
submission; the same text-only skill files are published there).

## Known limits

- Fit is metric-based, not a complete PowerPoint line-breaking engine; the PDF
  check is the final guard where text is extractable.
- PDF figure crops are raster at 300 dpi; vector originals are preferable.
- Export depends on LibreOffice Impress (or a `PPTX_SOFFICE` wrapper); if absent,
  the PPTX is kept and the result is `partial`, never “rendered”.
- The Skill verifies source-located consistency and format integrity; it does not
  certify scientific correctness.
