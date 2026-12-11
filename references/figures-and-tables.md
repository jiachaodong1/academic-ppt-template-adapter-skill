# Figures, tables and captions

## Sourcing figures

1. If the case supplies figure files (`.png/.jpg/.svg/.pdf`), use them.
2. Otherwise `source_index.py --figures-dir` crops the figure region from the paper
   PDF:
   - bitmap figures: union of `page.get_image_info()` bboxes above the caption
     (confidence `high`);
   - vector figures: union of `page.get_drawings()` bboxes above the caption within
     the caption's column (confidence `medium`);
   - output `work/figures/p<page>_Figure<N>.png` at 300 dpi;
   - the crop bbox, method, confidence and caption bbox are recorded.
3. If no crop is possible, report it — never draw a substitute chart.

SVG and PDF figure sources are rasterised to a temp PNG (`cairosvg` for SVG,
PyMuPDF page 0 for PDF) at ~1800 px width; the derivative and method are logged.

## Placement: contain, never stretch

- `contain_rect()` computes `scale = min(box_w/img_w, box_h/img_h)` and centres the
  image; width and height are both derived from the native aspect ratio.
- If a picture placeholder exists, it is filled with the picture, crop set to 0 on
  all four sides, and the shape frame is set to the contain rectangle. The
  placeholder remains a placeholder (`ph idx` intact).
- If no picture placeholder exists, the picture is added in the content rectangle
  and the empty body placeholder is removed so it cannot overlap the image.
- Multi-panel `images` are placed in a 1/2-column grid with equal cells; each
  panel keeps its own aspect ratio.

The audit fails `figure_integrity` if:

- `|native_ar - display_ar| / native_ar > 0.01`;
- any crop value is non-zero;
- the number of pictures on a slide differs from the plan/manifest;
- a caption on the slide differs from the indexed source caption (token overlap
  < 0.7);
- the figure/table numbering is not sequential in reading order (warning).

## Resolution

`effective_dpi = image_px_width / display_width_inches`.
Warnings: `< 120 dpi`; at `< 100 dpi` the audit escalates. Figure crops from PDF
are 300 dpi at render time; if the displayed size is large the effective DPI is
still reported.

## Captions and numbering

- Caption = source number + source caption text, verbatim: `Figure 2. AUROC by
  sampling strategy (n = 240 sites, p = 0.003).`
- The number is not re-numbered silently. If the talk shows only a subset, keep
  the paper's original numbers (Figure 2 stays Figure 2) and state the source.
- Body text may reference the figure number; the audit lists numbers seen on each
  slide and checks ordering.
- Captions are placed in a dedicated body placeholder (picture/caption layouts) or
  a caption text box below the image; they are never bulleted.
- A figure without a verified caption gets `caption: ""` and a warning — never an
  invented caption.

## Tables

- Native editable tables (`add_table`), not images.
- Header row uses theme accent1 fill with contrast-safe theme text; body text uses
  the theme minor font.
- Column widths: `col_widths` fractions, otherwise equal. Font starts at
  `font_pt` (default 12) and shrinks to `min_font_pt` (default 9) to fit; if it
  still does not fit the box, the audit reports an error.
- Caption sits below the table, no bullet, 11 pt theme text.
- Cell values participate in numeric grounding; every number must be in the source.
