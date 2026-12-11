# Content plan (`plan.json`)

The plan is the semantic layer. Scripts never read the paper to invent content;
the agent reads `source_text.md`/`source_index.json` and writes the plan. Every
slide is a claim plus its evidence.

## Top level

| Field | Required | Meaning |
|---|---|---|
| `case_id` | yes | copied into `result.json`; use the case's id |
| `meta` | yes | audience, duration, slide_count, typography floors, footer |
| `slides` | yes | ordered list; one object per slide |
| `title` | no | deck title for document properties |

### `meta`

| Field | Default | Meaning |
|---|---|---|
| `language` | `en` | used for continuation and date text |
| `audience` | `""` | recorded in notes/result |
| `duration_min` | — | informational; not used to cut content |
| `slide_count` | — | target; the builder may add continuation slides if needed |
| `min_body_pt` | `14` | hard floor; below this the builder paginates instead |
| `min_title_pt` | `22` | hard floor for title fit; 20 is acceptable for very tight boxes |
| `footer` | `""` | text for inherited footer placeholders |
| `page_numbers` | `true` | sequential page numbers on non-title slides |
| `continuation_suffix` | `" (cont.)"` | appended to split slide titles |
| `title`, `subject` | — | document properties |

## Slides

Common fields: `role`, `title`, `subtitle`, `bullets`, `columns`, `figure`,
`images`, `table`, `notes`, `takeaway`, `evidence`, `layout_hint`.

| Role | Required content | Layout capability used |
|---|---|---|
| `title` | `title`, `subtitle` | title + subtitle (or body fallback) |
| `section` | `title`, `bullets` | section header or title+body |
| `bullets` | `title`, `bullets` | title + one body placeholder |
| `two_col` | `title`, `columns` or `bullets` | title + two body placeholders |
| `figure` | `title`, `figure`/`images` | title + picture + caption body |
| `table` | `title`, `table` | title + body/table area |
| `conclusion` | `title`, `bullets` | title + body |
| `references` | `title`, `bullets` | title + body |
| `blank` | `title` (optional) | blank layout, no body |

### Bullets

```json
{"text": "Fixed schedule: AUROC 0.71 (95% CI 0.66–0.76)", "level": 0, "bold": false}
```

`level` 0–4 uses the template's own list style. Only the first level should carry
long sentences; nested levels are for definitions/caveats. Do not include the
bullet glyph — the template supplies it.

### Columns (`two_col`)

```json
"columns": [
  {"bullets": [{"text": "Wet weeks: +0.14 AUROC", "level": 0}]},
  {"bullets": [{"text": "Dry weeks: +0.01 (CI crosses 0)", "level": 0}]}
]
```

If `columns` is absent, the builder splits `bullets` in half. If the template has
only one body placeholder, it collapses to one column and records the substitution.

### Figure

```json
"figure": {
  "path": "/app/work/figures/p3_Figure2.png",
  "number": "Figure 2",
  "caption": "verbatim caption from the paper",
  "ref": "paper p.3 Fig. 2",
  "source_dpi": 300
}
```

- `path` must exist. `source_index.py --figures-dir` creates crops named
  `p<page>_Figure<N>.png`; prefer a supplied vector/raster original if present.
- `number` + `caption` are shown on the slide. They must come from the source;
  the audit compares them with the indexed caption.
- `ref` is the locator used by the evidence map.
- Use `images: [{path, number, caption, ref}, ...]` for a multi-panel figure; the
  builder places a grid and captions every panel.

### Table

```json
"table": {
  "headers": ["Policy", "Assays/week", "Detected of 18"],
  "rows": [["Fixed", "60", "9"], ["Adaptive", "60", "14"]],
  "caption": "Table 1. Monitoring outcomes by sampling policy.",
  "col_widths": [0.3, 0.2, 0.2, 0.3],
  "font_pt": 12,
  "min_font_pt": 9
}
```

Native editable table. Cell values are checked for numeric grounding.

### Evidence

```json
"evidence": [
  {"ref": "paper p.3 §3.1", "quote": "raised AUROC from 0.71"},
  {"ref": "paper p.3 Fig. 2", "quote": "AUROC by sampling strategy"}
]
```

- `ref` forms: `paper p.N §M`, `paper p.N Fig. K`, `paper p.N Table K`,
  `starting deck slide N`, or a section title. Page numbers must exist in the
  indexed source.
- `quote` is verbatim (case/whitespace/dash-insensitive). Non-verbatim quotes are
  reported; fix them rather than deleting the evidence.
- Every slide needs evidence, including title/section/references (use the abstract,
  section or reference page).

## Claim design

1. Read the abstract, results and limitations first; write the one-sentence
   takeaway of the talk.
2. Build the storyline: title → question/gap → method → result 1 → result 2 →
   limitation → conclusion. 8–14 slides for 10–15 minutes.
3. Each content slide title is a **claim** (“Adaptive sampling raised AUROC from
   0.71 to 0.82”), not a label (“Results”). Bullets are the evidence.
4. Put numbers in the bullets exactly as they appear in the paper. If the paper
   states a range/CI, keep the full range; do not round silently.
5. Put the caveat in the limitations slide and in speaker notes — do not hide it.
6. Mark uncertainty explicitly: if a value/claim cannot be located, write
   `"uncertainty": "not located in source"` on the slide and do not state it as fact.

## Lint before building

`run_all.py` normalises the plan and reports missing titles/body/figures. The audit
then checks text fit, evidence pages, quote verbatimness and numeric grounding.
Iterate on the plan, not on the generated deck; the build is deterministic.
