# Add a Mermaid diagram to a Word document

A convenience wrapper around
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
that renders a Mermaid diagram, or a list of them, and inserts it into
an `rdocx` document object as editable shapes.

## Usage

``` r
body_add_mermaid(
  doc,
  mermaid_code,
  start_id = NULL,
  timeout = 120L,
  orientation = c("auto", "portrait", "landscape"),
  auto_aspect = 1.3,
  page_margins_in = NULL,
  mermaid_config = NULL,
  max_scale = 1,
  page_width_in = NULL,
  page_height_in = NULL,
  ...
)
```

## Arguments

- doc:

  An `rdocx` object from
  [`officer::read_docx()`](https://davidgohel.github.io/officer/reference/read_docx.html).

- mermaid_code:

  Mermaid source: a character vector, whose lines are joined with
  newlines into one diagram; or a list of such vectors, which are
  rendered in one run of the browser and added in order, each as a
  single call would add it (its own section when it needs one, shape ids
  following on). If any diagram of a list fails to render, the call
  stops with that diagram's error, naming its position, and adds
  nothing.

- start_id:

  Integer. Id of the drawing. Default `NULL`, meaning one more than the
  largest id already used by a `wp:docPr` or any `cNvPr` in the document
  body (1 for an empty document), so repeated calls on one document
  never produce duplicate ids. An explicit value is used as given. For a
  list, the first diagram's id.

- timeout:

  Seconds each diagram may take, per diagram, Node and Chrome start-up
  included; Chrome can be slow to start the first time. The bridge is
  given this less a start-up allowance (never under 5 seconds) as its
  own limit for each page. A list of diagrams shares one run of the
  bridge, which is allowed the number of diagrams times `timeout`.

- orientation:

  Page orientation for the output document: `"portrait"`, `"landscape"`,
  or `"auto"` (default). Auto chooses landscape only when the diagram is
  wider than `auto_aspect` (width/height) **and** would not fit the
  portrait content width at the size it is drawn (its width at 96 px per
  inch, times `max_scale`). A small wide diagram therefore stays
  portrait. With `page_width_in` or `page_height_in` given there is
  nothing to decide: auto is portrait, fitted to that space.

- auto_aspect:

  Numeric. Aspect-ratio threshold used when `orientation = "auto"`.
  Diagrams wider than this ratio are landscape. Default `1.3`.

- page_margins_in:

  Page margins in inches. Controls how much of the physical page is
  available for the diagram. Can be:

  - `NULL` (default): use built-in defaults (1" margins, A4).

  - A single number: the same margin on all four sides.

  - A named numeric vector with any subset of `top`, `bottom`, `left`,
    `right`; unspecified sides default to `1`.

  The content area is computed from an A4 page (8.27" x 11.69" portrait,
  11.69" x 8.27" landscape) minus the supplied margins. For other sizes
  give `page_width_in` / `page_height_in`.

- mermaid_config:

  `NULL`, or a named list of Mermaid configuration, for example
  `list(theme = "forest")`; see
  [`render_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/render_mermaid.md).

- max_scale:

  Numeric. Largest size, as a multiple of Mermaid's own: the default `1`
  never enlarges a small diagram; `Inf` fills the page.

- page_width_in, page_height_in:

  Numeric or `NULL`. The space, in inches, the diagram may fill. `NULL`
  (default): the content area of the page the orientation and margins
  give.

- ...:

  Other arguments passed to
  [`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md):
  `font_scale`, `word_font_family`, `align`, `min_stroke_pt`,
  `alt_text`, `links`, `embed_images`. The drawing is placed in line
  with the text, in its own paragraph. Its pictures and click links are
  added to the document, so the saved file is complete.

## Value

The modified `rdocx` object (invisibly).

## Details

When the resolved orientation is landscape, or when `page_margins_in` is
supplied, the diagram gets its own section. Anything already in the
document is first closed in a section that keeps the document's existing
layout, so earlier pages are not reformatted; the diagram then follows,
and a section break carrying its page size and margins ends it. No
leading break is added when the diagram is the first thing in the
document. A portrait diagram with default margins adds no section
properties.

## Examples

``` r
if (FALSE) { # \dontrun{
library(officer)
# Auto orientation, narrow margins
doc <- read_docx() |>
  body_add_mermaid("flowchart LR\n  A[Start] --> B[End]",
                   page_margins_in = 0.5)
print(doc, target = "output.docx")
} # }
```
