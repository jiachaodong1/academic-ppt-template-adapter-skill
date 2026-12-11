# Output contract (`result.json`)

`result.json` is written to the output directory. It has a stable core plus any
`output_contract` fields found in `/input/case.json`.

## Core fields

| Field | Meaning |
|---|---|
| `case_id` | from `--case-id`, `case.json.case_id/id`, or the input directory name |
| `status` | `success`, `partial`, `failed` (see semantics) |
| `summary` | one-paragraph roll-up |
| `inputs` | input dir, template path, starting deck, source paths, raw `case_json` echoed |
| `outputs` | pptx, pdf, previews dir, evidence map, audit, build log, result path |
| `deck` | slide_count, slide list (index/title/role/layout), layouts_used, continuation_slides |
| `checks.gates` | every gate with `status` and `detail` |
| `checks.errors/warnings` | audit finding counts |
| `checks.render_status`, `checks.render_pages` | export status and page count |
| `checks.font_substitutions` | theme fonts not found in the PDF |
| `evidence` | slide_count, unresolved_locators, evidence_status |
| `sources` | each source path + SHA-256 |
| `uncertainties` | deduplicated list of input/build/audit/render concerns |
| `changes` | build decisions, removed template slides, `theme_unchanged` |
| `artifacts` | relative path, bytes, SHA-256 for every output file |
| `steps` | script, return code, stderr tail for each pipeline step |
| `limitations` | e.g. export not verified, no source index |
| `output_contract_source` | the raw `case.json.output_contract`, if provided |

If `case.json.output_contract` is an object, its keys are merged with
`setdefault` (they never overwrite the core status/check fields). This makes
platform-specific fields visible without pretending they were generated.

## Status semantics

- **success** — deck built, all audit gates pass, export verified, no unresolved
  warnings that affect the artifact.
- **partial** — the deck exists but at least one of: a warning gate, a recorded
  uncertainty (font substitution, skipped/ failed export, unverified quote), or a
  non-blocking audit warning. The `limitations` and `uncertainties` fields explain
  exactly why. A partial result is never silently upgraded.
- **failed** — no deck or the audit/render found blocking errors; the reason is in
  `summary`, `steps[].stderr_tail` and `limitations`.

## Gate names

`package`, `theme_preserved`, `layout_inheritance`, `text_fit`, `no_overlap`,
`content_coverage`, `figure_integrity`, `batch_consistency`, `grounding`,
`export_render`.

Each gate detail is structured (counts, lists, paths) so a reviewer can rerun the
check rather than trust a boolean.

## Evidence map (`evidence_map.json`)

Per slide:

```json
{
  "slide": 6, "plan_index": 6, "role": "figure",
  "claim": "The improvement accumulates across the season",
  "title": "...", "layout": "图文说明 Figure Story", "layout_method": "signature",
  "evidence": [{"ref": "paper p.3 Fig. 1", "quote": "...", "page": 3, "status": "located"}],
  "figure": {"number": "Figure 1", "caption": "...", "ref": "paper p.3 Fig. 1",
             "rendered": [{"path": "...", "effective_dpi": 168.0, ...}]},
  "notes": "[Takeaway] ... [Evidence] ... [Slide] plan index 6",
  "status": "verified", "findings": []
}
```

`evidence_map.md` is the same as a reviewer table. Unresolved locator counts are
surfaced at the top; do not hide them.

## Reproducibility

All outputs are deterministic given the same template, plan, source index and
renderer. `artifacts[]` contains SHA-256 for each file, and `steps[]` contains the
exact commands. A reviewer can rerun any stage with the commands in
`references/verification-and-troubleshooting.md` and compare hashes/logs.
