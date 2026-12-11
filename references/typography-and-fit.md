# Typography, fitting and pagination

## Base sizes (inheritance first)

For every placeholder the builder reads, in order:

1. the layout placeholder's `a:lstStyle/a:lvlNpPr/a:defRPr@sz` (levels 1–5);
2. the master's `p:txStyles/p:titleStyle` (titles) or `p:bodyStyle` (body);
3. role defaults: title 32 pt (center title 44), body 20 pt with a 0.9 step down,
   caption/other 12–18 pt.

If a slide fits at the base size, **no explicit font size is written**: the text
keeps inheriting the template style. Explicit sizes appear only when the fitter has
to shrink, and the decision (factor, estimated height, box height) is recorded in
`build_log.json.decisions`.

## Measurement

`Measurer` resolves a real font file with `fc-match` and measures with Pillow. For
mixed Chinese/English it uses a CJK-capable fallback font (Droid Sans Fallback /
Noto Sans CJK / WenQuanYi) so glyph widths are realistic. If no font is available,
a conservative per-character em model is used. Line height is 1.2× the size plus
0.35× size paragraph spacing; a 0.02 in safety margin is applied to the box height.

## Size ladder and floors

Titles: `1.0, 0.95, 0.9, 0.85, 0.8, 0.75, 0.7, 0.65, 0.6`, never below
`meta.min_title_pt` (default 22; 20 for very constraining boxes).
Body: same ladder, never below `meta.min_body_pt` (default 14).
Captions: down to 9–12 pt; a caption is never truncated or bulleted.
Footer/page numbers: 9 pt, theme font.

“Fit” means `estimated_height <= box_height - 0.02 in`. A refusal is explicit: if
no ladder step satisfies the floor, the builder records an error and the deck
status becomes `partial` — the text is not silently squeezed.

## Overflow strategy

1. **Shrink within the ladder** (per placeholder, independently).
2. **Paginate** if still overflowing: the paragraphs are greedily packed at the
   floor size; the first part stays on the slide, the rest goes to continuation
   slides using the same layout, title + `meta.continuation_suffix`, same evidence
   and notes. At most 4× the plan length is allowed (guard against loops).
3. **Figure captions** reserve their own band below/next to the image; if the
   caption is longer than the band, the image area is reduced (never below ~1 in)
   and the caption is fitted at 9–12 pt. If a single caption is still too long it
   is flagged, not cut.
4. **Two-column**: each column is fitted independently; overflow from either
   column goes to continuation slides (single column, recorded).
5. **Title**: fitted first; the layout chooser rejects layouts whose title box
   cannot fit the actual title at the floor. If no layout fits, the warning is
   recorded and the plan should shorten the title.

## Formatting via theme

- Placeholder runs: do not set `latin/ea/cs` typefaces; keep the template's
  inherited font.
- Added text boxes: `+mj-lt`/`+mn-lt` and `+mj-ea`/`+mn-ea`.
- Colors: inherited or `schemeClr` theme references. No RGB hex in slide text.
- Bold is used only where the plan marks `"bold": true` (e.g. a key number); the
  template's emphasis is otherwise preserved.

## Reading-order checklist for the agent

- Title = claim, not a section label.
- ≤ 6 bullets per slide, ≤ 2 nesting levels; each bullet is one idea.
- Body text ≥ 14 pt in the rendered PDF; if the audit reports a smaller size,
  shorten the plan text or split the slide.
- Speaker notes describe what the audience should look at; they are not a dump of
  the paper.
- References/acknowledgements are slides too — keep them readable.

## Why not PowerPoint autofit?

`normAutofit`/`spAutoFit` would let the renderer shrink text invisibly and
unboundedly, which is the failure mode this skill exists to avoid. The builder
writes explicit sizes only after a measured decision and leaves `bodyPr` autofit
alone; the audit re-estimates with those sizes and the PDF check confirms the text
is present and inside the page.
