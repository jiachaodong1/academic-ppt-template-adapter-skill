# Layout, master and theme inheritance

## What “real inheritance” means here

A generated slide has this structure:

```
slide.xml  --r:id-->  slideLayoutN.xml  --r:id-->  slideMasterM.xml  --r:id-->  themeK.xml
   ph idx/type              fits placeholder            txStyles/colors           fonts/colors
```

The deck is created by opening the template and calling `slides.add_slide(layout)`.
The slide part therefore points at the template's own layout part; it is not a
copy or a lookalike. Slide placeholders carry only `ph idx/type` and an empty
`spPr` — position, size, font and color come from the layout/master/theme.

`build_log.json` / `audit.json` record:

- `layout_part`, `layout_method` (`explicit_name`, `signature`,
  `signature_override`, `fallback_blank`) per slide;
- every slide placeholder's `idx/type` and whether it has an explicit transform;
- `theme_before` / `theme_after` SHA-256 and `theme_unchanged`;
- contrast ratios for body text and accent on the background.

`audit_deck.py` fails `layout_inheritance` if a slide uses a layout part that is
not in the template, or if a slide placeholder has no matching layout placeholder.

## Capability signature and matching

`deckkit.layout_info()` extracts, for every layout:

- `xml_type` (`title`, `obj`, `twoObj`, `secHead`, `titleOnly`, `picTx`, `blank`,
  `custom`, …);
- counts of title/content/picture/subtitle placeholders (meta placeholders
  `idx 10/11/12` excluded);
- placeholder rectangles (inches), title box, content boxes, picture box;
- `is_vertical` (vertical-text layouts are avoided unless nothing else works).

`choose_layout()` scores layouts for the requested role:

1. Hard requirements: title when the role needs one; body count; picture for
   `figure` (with a documented fallback when no picture placeholder exists).
2. Standard `type` hint (+40), bilingual name hint (`content/内容`, `two/两栏`,
   `picture/图文`, `section/章节`, …).
3. Picture placeholder (+30), subtitle (+15), two bodies for `two_col` (+15).
4. For `figure`: a bottom title (`title_top > 45%` of slide height) is heavily
   penalised; a wide (`>=55%` slide) and tall (`>=0.9in`) top title is rewarded.
5. If an explicit `layout_hint` is given but its title box cannot fit the actual
   title at `min_title_pt`, a layout that does fit is chosen and the override is
   recorded (`layout_override_for_title`) — the hint never forces unreadable text.

## Placeholder mapping

| Role need | Preferred placeholder | Fallback |
|---|---|---|
| Title | `TITLE`/`CENTER_TITLE` | theme text box at the layout title rect, or top of content area |
| Subtitle | `SUBTITLE` | first body placeholder, then text box |
| Body | `BODY`/`OBJECT` | theme text box in content rectangle |
| Caption | body placeholder on a picture/caption layout | dedicated text box under the image |
| Picture | `PICTURE` placeholder | `add_picture` inside the content area |
| Two columns | two body placeholders (sorted by x) | single-column collapse, recorded |
| Footer/page | inherited `FOOTER`/`SLIDE_NUMBER` placeholders cloned from the layout | theme text box at the layout's meta rect or bottom margin |

python-pptx does not clone footer/date/slide-number placeholders when adding a
slide. `clone_meta_placeholders()` copies `FOOTER` and `SLIDE_NUMBER` from the
layout into the slide so their position/format is inherited. `DATE` is **not**
cloned (an empty date placeholder renders as a default date in LibreOffice).

## Theme rules

- Never edit `ppt/theme/themeN.xml`; the theme hash must be identical before/after.
- Do not set explicit typefaces on inherited placeholder runs. Inherited text
  resolves through the layout's list style to the theme's major/minor fonts.
- Added text boxes use `+mj-lt`/`+mn-lt` and `+mj-ea`/`+mn-ea` (theme references)
  so they still follow the template if the theme changes.
- Color: inherited by default. Added elements use `schemeClr` theme colors
  (accent1, tx1) — never hard-coded brand values.
- `template_profile.json.font_availability` reports whether the theme fonts are
  installed (`fc-match`). Missing fonts are reported; the PPTX still keeps the
  theme font, and the PDF export substitution is listed in `render_report.json`.

## Multi-master templates

The builder iterates all `prs.slide_masters[*].slide_layouts` and keeps each
layout's master/theme relationship. `theme_info`/`all_theme_hashes` check every
master's theme. If a template has several masters, a slide's layout determines
which theme applies; no cross-master copying is performed.

## Common failure modes and handling

| Symptom | Cause | Handling |
|---|---|---|
| Layout name is localized or custom (`xml_type=custom`) | Name matching alone fails | signature matching by placeholder counts/geometry |
| Title box is a narrow strip at the bottom (`picTx` in 4:3 templates) | designed for a short label | title-fit filter chooses a top-title layout; otherwise override is recorded |
| No picture placeholder | content-only layout | picture added in the content rect; empty body removed to avoid overlap |
| Footer disappears | python-pptx does not clone meta placeholders | meta placeholders cloned from the layout |
| Date “1/27/13” appears | empty date placeholder | DATE placeholders are not cloned |
| Theme font missing | not installed on the machine | keep theme font in PPTX; record substitution; do not hard-code a replacement |
