# Build the DrawingML for a Mermaid diagram

Turns a rendered diagram into one Word paragraph holding the diagram as
an in-line group of editable shapes. Most users call
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
or
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md),
which render the diagram and pass their `...` here.

## Usage

``` r
build_diagram_xml(
  x,
  start_id = 1L,
  page_width_in = NULL,
  page_height_in = NULL,
  font_scale = 1,
  word_font_family = NULL,
  align = c("center", "left", "right"),
  max_scale = 1,
  min_stroke_pt = 0.75,
  alt_text = NULL,
  links = c("shape", "field", "none"),
  embed_images = TRUE,
  ...
)
```

## Arguments

- x:

  A `mermaid_render` from
  [`render_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/render_mermaid.md),
  or the scene built from one (the `scene` field of a
  [`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
  result).

- start_id:

  Integer. Id of the drawing; its shapes take the following ids. Use the
  `next_id` of the previous diagram when one document holds several.

- page_width_in, page_height_in:

  Numeric, or `NULL` for the default. The space, in inches, the diagram
  may fill (default: A4 portrait with 1 inch margins). Each must be one
  finite positive number.

- font_scale:

  Numeric. Multiplies every text size. Values below 1 help when
  `word_font_family` is wider than the font Mermaid measured. Shapes do
  not grow with the text, so above 1 labels can leave their shapes.

- word_font_family:

  Character. Font for all text. Default `NULL`: the font the browser
  used, which is the one the labels were measured in. Equations
  (`$$...$$` formulas) stay in Cambria Math. Whether a label fits its
  shape is decided when the scene is built, from this font and
  `font_scale`. If `x` is a ready-made scene, it keeps the slack it was
  built with, and a `word_font_family` or `font_scale` given here does
  not change which labels fit.

- align:

  Horizontal alignment of the drawing: `"center"`, `"left"` or
  `"right"`.

- max_scale:

  Numeric. Largest size, as a multiple of Mermaid's own (96 px per inch,
  so 16 px text is 12 pt). Default `1` never enlarges a small diagram;
  `Inf` fills the page.

- min_stroke_pt:

  Numeric. Thinnest line drawn, in points (default 0.75), so that lines
  stay visible on a shrunk diagram. When the floor lifts the diagram's
  thinnest line, the other lines are thickened in proportion, so they
  keep their widths relative to each other, but the lift takes no line
  above twice the floor nor above its width at Mermaid's own size.

- alt_text:

  Character. Alternative text for the drawing. Default `NULL`: the
  diagram's `accDescr`, else its `accTitle`, else none.

- links:

  How Mermaid's links (`click X href`; web and mail addresses only) are
  written: `"shape"` (default) makes each linked shape a click target,
  which needs a relationship in the document (see Details); `"field"`
  wraps the linked text in a Word `HYPERLINK` field, which needs nothing
  else but links only shapes that hold text; `"none"` leaves links out.

- embed_images:

  Logical. Draw the pictures the diagram holds (default `TRUE`), which
  need parts in the document (see Details); `FALSE` leaves them out with
  a `mermaid2drawml_unsupported` warning.

- ...:

  The arguments of earlier versions `ast`, `margin_in`, `default_fill`,
  `default_stroke`, `default_text_color` and `stroke_width_pt` are
  ignored with a warning (colours and line widths now come from the
  diagram itself). Anything else is an error.

## Value

A list: `xml`, the `<w:p>` for
[`officer::body_add_xml()`](https://davidgohel.github.io/officer/reference/body_add_xml.html);
`next_id`, the first id the drawing did not use; `links`, a tibble of
`rel_id` (the placeholder in the XML) and `url`, one row per linked URL;
`images`, a tibble of `rel_id` (the placeholder) and `bytes` (a list of
PNG files as raw vectors), one row per distinct picture. Both have no
rows when the XML needs nothing else.

## Details

The diagram keeps Mermaid's proportions and is shrunk to fit the page if
it is larger; text shrinks with it. Main text below 7 pt signals a
`mermaid2drawml_small_text` warning, whose `points` field holds that
size, and parts of the diagram that cannot be drawn as shapes (`<use>`
elements, pictures the browser could not read, pictures left out with
`embed_images = FALSE`) a `mermaid2drawml_unsupported` one, whose `tags`
field names them: `"image"` for pictures, `"math"` for a formula Word
could not be given, which is written as plain text.

Pictures and click links need parts of the Word document package that a
paragraph's XML cannot carry. The XML refers to them by placeholder ids,
listed in the result's `images` and `links`, and
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
adds them to the document. When either has rows, the XML alone is not
complete: before inserting it yourself with
[`officer::body_add_xml()`](https://davidgohel.github.io/officer/reference/body_add_xml.html),
replace each image `rel_id` in the XML by the path of a PNG file holding
its `bytes` (officer then embeds the file when the document is saved),
and add each link as an external hyperlink relationship of the document
body (`officer::docx_body_relationship(doc)$add()`), replacing its
`rel_id` by that relationship's id. Or use `links = "field"` and
`embed_images = FALSE`, which give XML that needs nothing else.
