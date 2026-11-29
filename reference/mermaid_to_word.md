# Convert a Mermaid diagram to editable Word shapes

Renders the diagram in a headless browser with Mermaid itself, then
turns what the browser drew into DrawingML: one in-line drawing of
grouped, editable Word shapes. Every Mermaid diagram type is converted.
Colours, line widths, dashes and fonts are the ones the browser
computed, so themes, `classDef`, `style` and `linkStyle` are honoured;
labels sit inside their shapes with Mermaid's own line breaks.

## Usage

``` r
mermaid_to_word(
  mermaid_code,
  start_id = 1L,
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

- mermaid_code:

  Mermaid source: a character vector, whose lines are joined with
  newlines into one diagram; or a list of such vectors, which are
  rendered in one run of the browser (much faster than one call each)
  and give a list of diagrams.

- start_id:

  Integer. Id of the drawing; its shapes take the following ids.
  Increment between diagrams in the same document to avoid id collisions
  (see
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md),
  which picks a free one automatically). For a list, the first diagram's
  id; each next diagram starts at the previous one's `next_id`. Default
  `1L`.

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
  `alt_text`, `links`, `embed_images`.

## Value

A `mermaid_word_diagram` object with fields:

- `xml`: DrawingML XML string ready for
  [`officer::body_add_xml()`](https://davidgohel.github.io/officer/reference/body_add_xml.html)

- `scene`: what was drawn, one row per Word shape or group
  (`scene$items`)

- `type`: the Mermaid diagram type

- `start_id`, `next_id`: the drawing's id and the next free id, for
  chaining diagrams

- `orientation`: resolved orientation (`"portrait"` or `"landscape"`)

- `margins`: normalised margin list, or `NULL` if `page_margins_in` was
  not supplied

- `links`, `images`: the hyperlinks and pictures the XML refers to by
  placeholder ids (see
  [`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)).
  When either has rows the XML alone is not complete:
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
  adds them to the document; to insert the XML yourself, do what the
  Details of
  [`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)
  describe, or use `links = "field"` and `embed_images = FALSE`.

For a list of sources, a list of these, in order; a diagram that could
not be rendered holds its error condition instead (see
[`render_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/render_mermaid.md))
and uses no ids.

## Details

Requires Node.js and the package's Node.js dependencies. Run
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
once after installation.

## Examples

``` r
if (FALSE) { # \dontrun{
d <- mermaid_to_word("flowchart TB\n  A[Start] --> B[End]")
print(d)
ds <- mermaid_to_word(list("pie\n  \"a\" : 1", "flowchart LR\n  A --> B"))
} # }
```
