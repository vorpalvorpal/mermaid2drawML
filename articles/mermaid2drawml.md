# Getting Started with mermaid2drawml

``` r

library(mermaid2drawml)
```

## Introduction

`mermaid2drawml` converts [Mermaid](https://mermaid.js.org/) diagrams of
any type into natively editable Microsoft Word shapes (DrawingML
`wps:wsp` format). Unlike embedding a static image, the resulting shapes
can be selected, moved, resized, and reformatted directly inside Word,
and each label sits inside its shape.

Mermaid itself lays out and draws the diagram in a headless browser. The
browser reports every shape it drew, with its computed colours, line
styles, fonts and text layout, so Word output matches what you see in a
browser, including themes, `classDef`, `style` and `linkStyle`. The
package integrates with
[officer](https://davidgohel.github.io/officer/), making it easy to
insert diagrams from R Markdown reports.

## Setup

Install Node.js (≥ 18) and npm, then run once after installing the R
package:

``` r

setup_mermaid2drawml()
```

The packages include the Font Awesome and logo icon packs Mermaid needs
to draw icons, and the tidy-tree layout for mindmaps. If you are
upgrading from an earlier version, run
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
again: without the icon packs, Mermaid draws a placeholder instead of an
icon, and `layout: tidy-tree` is not available.

You can verify the installation at any time:

``` r

check_mermaid2drawml()
```

## Basic Usage

### `mermaid_to_word()`

The primary function renders Mermaid syntax via the Node.js bridge and
builds DrawingML XML:

``` r

diagram <- mermaid_to_word(
  "flowchart TB
    A[Collect Data] --> B{Quality Check}
    B -->|Pass| C[Analyse]
    B -->|Fail| D[Reject]
    C --> E[Report]"
)

print(diagram)
```

The returned `mermaid_word_diagram` object contains:

- `$xml` — the raw DrawingML XML string ready for
  [`officer::body_add_xml()`](https://davidgohel.github.io/officer/reference/body_add_xml.html)
- `$scene` — what was drawn: `$scene$items` has one row per Word shape
  or group
- `$type` — the Mermaid diagram type
- `$start_id`, `$next_id` — the drawing’s shape ID and the next free one
  (needed when adding multiple diagrams)
- `$orientation` — `"portrait"` or `"landscape"`, as resolved
- `$margins` — the page margins you gave, as a list, or `NULL`
- `$links`, `$images` — the hyperlinks and pictures the XML refers to
  (see “Building documents yourself”)

### `body_add_mermaid()`

For direct insertion into a Word document:

``` r

library(officer)

doc <- read_docx() |>
  body_add_par("Flowchart of the process", style = "heading 2") |>
  body_add_mermaid(
    "flowchart TB
      A[Start] --> B[Process] --> C[End]"
  )

print(doc, target = "output.docx")
```

## Using in R Markdown

[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
adds a diagram to an officer document. It cannot add one to a document
that
[`rmarkdown::word_document`](https://pkgs.rstudio.com/rmarkdown/reference/word_document.html)
is building: knitr hands that document to pandoc, which has its own copy
of the body. Printing an officer document from a chunk, for example to
`knitr::fig_path(".docx")`, writes a separate file, and the knitted
document gets no diagram.

What works is to give pandoc the diagram’s XML as a raw `openxml` block.
The chunk needs `results = "asis"`. Ask for self-contained XML with
`links = "field"` and `embed_images = FALSE`, because pandoc has nowhere
to put a hyperlink relationship or a picture file:

```` markdown
---
output: word_document
---

```{r diagram, echo = FALSE, results = "asis"}
library(mermaid2drawml)

d <- mermaid_to_word(
  "flowchart LR\n  A[Input] --> B[Transform] --> C[Output]",
  links = "field", embed_images = FALSE
)
cat("```{=openxml}\n", d$xml, "\n```\n", sep = "")
```
````

The XML declares its own namespaces, so pandoc can place it in its
document. A document knitted this way (pandoc 3.8.3) opens in Word with
the drawing between the paragraphs before and after it, and a link on a
node survives Word’s export to PDF.

Two limits. Pictures are left out (with a `mermaid2drawml_unsupported`
warning when the diagram has any), and links are written as fields,
which link only shapes that hold text. The diagram is sized for an A4
page with 1 inch margins unless you pass `page_width_in` and
`page_height_in` (see “Fitting the page”). If you call
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
more than once in a document, pass each call the previous `next_id` as
`start_id`.

If you need pictures or shape links, build the document with officer
instead: make it in an R script with
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
and save it with [`print()`](https://rdrr.io/r/base/print.html).

## Layout and Sizing Options

[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
and
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
take `max_scale`, `page_width_in` and `page_height_in` as named
arguments. The other arguments below are passed on to
[`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md).
See “Fitting the page” below for the size and page arguments:

| Parameter | Default | Description |
|----|----|----|
| `page_width_in` | `NULL` | Width (inches) the diagram may fill; default: the content area of the page |
| `page_height_in` | `NULL` | Height (inches) the diagram may fill; default: the content area of the page |
| `max_scale` | 1 | Largest size relative to Mermaid’s own; `Inf` fills the page |
| `font_scale` | 1 | Multiplies every text size. Shapes keep their size, so above 1 labels can leave them |
| `word_font_family` | `NULL` | Font for all text, except formulas, which stay in Cambria Math (default: the font Mermaid used) |
| `min_stroke_pt` | 0.75 | Thinnest line drawn, in points |
| `align` | `"center"` | Horizontal alignment of the drawing |
| `alt_text` | `NULL` | Alternative text (default: `accDescr` or `accTitle`) |
| `links` | `"shape"` | How links are written: `"shape"`, `"field"` or `"none"` |
| `embed_images` | `TRUE` | Embed pictures; `FALSE` leaves them out |

Mermaid’s own configuration goes in `mermaid_config`:

``` r

diagram <- mermaid_to_word(
  "flowchart LR\n  A --> B --> C",
  page_width_in = 5.0,
  mermaid_config = list(theme = "forest")
)
```

## Fitting the page

A diagram is drawn at Mermaid’s own size (96 pixels to the inch), shrunk
if it does not fit. It shrinks to fit both the width and the height of
the space it may fill, and keeps its proportions. Text shrinks with it.
It is never enlarged beyond `max_scale` times Mermaid’s size (default
1); `max_scale = Inf` lets a small diagram grow to fill the space. The
drawing always takes its full declared size, including Mermaid’s own
padding, so a diagram has some white space at its edges.

| Argument | What it does |
|----|----|
| `orientation` | `"portrait"`, `"landscape"` or `"auto"` (default) |
| `auto_aspect` | with `"auto"`, the width-to-height ratio above which a diagram counts as wide (default 1.3) |
| `page_margins_in` | margins in inches: one number, or a named vector with any of `top`, `bottom`, `left`, `right` (the others are 1) |
| `page_width_in`, `page_height_in` | the space, in inches, the diagram may fill |
| `max_scale` | the largest size, as a multiple of Mermaid’s own |

With `"auto"`, a diagram goes on a landscape page only when it is wide
(above `auto_aspect`) **and** would not fit the portrait width at the
size it is drawn. A small wide diagram stays portrait. If you give
`page_width_in` or `page_height_in`, `"auto"` is portrait and the
diagram is fitted to the space you gave.

[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
puts a landscape diagram, or one with `page_margins_in`, in a section of
its own. Earlier pages keep their layout.

**Every page size the package assumes is A4.** The default space is A4
portrait with 1 inch margins (6.27 by 9.69 inches). The content area is
worked out from an A4 page (8.27 by 11.69 inches), and a section that
the package adds for a landscape diagram or for its own margins is an A4
section, whatever size the rest of your document is. For a Letter
document, pass `page_width_in = 6.5` and `page_height_in = 9` for 1 inch
margins, and expect the section of a landscape diagram or one with
`page_margins_in` to be A4.
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
only builds the XML; the section is added by
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md).

## Multi-Diagram Documents

When adding multiple diagrams to a single document, chain `start_id` /
`next_id` to avoid shape ID collisions (Word requires unique IDs):

``` r

library(officer)

d1 <- mermaid_to_word(
  "flowchart TB\n  A --> B",
  start_id = 1L,
  links = "field", embed_images = FALSE   # XML that needs nothing else
)

d2 <- mermaid_to_word(
  "flowchart LR\n  C --> D --> E",
  start_id = d1$next_id,   # pick up where d1 left off
  links = "field", embed_images = FALSE
)

doc <- read_docx() |>
  officer::body_add_xml(d1$xml) |>
  body_add_par("") |>
  officer::body_add_xml(d2$xml)

print(doc, target = "multi.docx")
```

## Several diagrams in one browser launch

Starting Node and Chrome is most of the time a single render takes (a
few seconds). Give
[`render_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/render_mermaid.md)
or
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
a list of diagrams and they are rendered in one launch, so N diagrams
cost about one launch instead of N. A character vector is still one
diagram. The result is a list; a diagram that fails holds its error
condition in its slot.
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
numbers each diagram’s shapes on from the previous one’s `next_id`.
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
takes a list too: it adds the diagrams in order, each as a single call
would. If one of them failed to render, it stops with that diagram’s
error, whose message says which one (“diagram 2 of 3”), before it adds
anything. The error keeps its class and fields, so `e$mermaid_message`
still works.

``` r

ds <- mermaid_to_word(list(
  "flowchart LR\n  A --> B",
  "pie\n  \"a\" : 1\n  \"b\" : 2"
))
failed <- vapply(ds, inherits, logical(1), what = "error")
```

## Handling problems

The package’s conditions have classes and carry data:

| Condition | When | Field |
|----|----|----|
| `mermaid2drawml_unsupported` (warning) | a part of the diagram could not be drawn | `tags`: the parts left out (`"image"`, `"math"` and others) |
| `mermaid2drawml_small_text` (warning) | most of the text comes out below 7 pt | `points`: the size most of the text is set at |
| `mermaid2drawml_deprecated` (warning) | you passed an argument of an earlier version (`ast`, `margin_in` and others) |  |
| `mermaid2drawml_syntax_error` | Mermaid cannot parse or draw the diagram | `mermaid_message`: Mermaid’s own message |
| `mermaid2drawml_timeout` | the render ran out of time | `timeout`: the limit, in seconds. When the page itself timed out, also `mermaid_message` |
| `mermaid2drawml_render_error` | any other failure of the bridge or browser |  |
| `mermaid2drawml_setup` | Node.js or the Node packages are missing or out of date |  |
| `mermaid2drawml_old_node` (warning) | Node.js is older than version 18 |  |
| `mermaid2drawml_incomplete_setup` (warning) | [`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md) finished but a package is missing or at the wrong version |  |
| `mermaid2drawml_bad_input` | `mermaid_code` is an empty list, or `x` is not a render or a scene |  |
| `mermaid2drawml_bad_margins` | `page_margins_in` is not valid, or leaves no room on the page |  |
| `mermaid2drawml_bad_arg` | `page_width_in` or `page_height_in` is not one positive number |  |
| `mermaid2drawml_unknown_arg` | an argument that does not exist |  |
| `mermaid2drawml_officer_api` | the installed officer cannot add links the way the package needs; use `links = "field"` |  |

`render_mermaid(timeout = )` is a limit for each diagram, Node and
Chrome start-up included. A list of n diagrams may take n times
`timeout` in all. `render_mermaid(svg = TRUE)` also keeps the SVG
Mermaid drew, in `svg`, to look at when a conversion seems wrong.

``` r

result <- tryCatch(
  mermaid_to_word("flowchart LR\n  A -->"),
  mermaid2drawml_syntax_error = function(e) {
    message("Mermaid says: ", e$mermaid_message)
    NULL
  },
  mermaid2drawml_timeout = function(e) {
    message("No answer in ", e$timeout, " seconds")
    NULL
  }
)

withCallingHandlers(
  mermaid_to_word("flowchart LR\n  A --> B"),
  mermaid2drawml_unsupported = function(w) {
    message("Left out: ", paste(w$tags, collapse = ", "))
    invokeRestart("muffleWarning")
  }
)
```

## Supported Mermaid Syntax

Every diagram type Mermaid draws is converted: flowcharts, sequence,
class, state, entity-relationship, requirement, Gantt, pie, mind map,
timeline, kanban, XY, quadrant, sankey, architecture, C4 and the others.
Flowchart node shapes that Word has the same figure for (rectangles,
rounded rectangles, stadiums, diamonds, circles, hexagons,
parallelograms, trapezoids, cylinders, documents and more) become that
Word preset when the label fits it. Where the label fits the shape’s box
but not the preset’s text area (common for circles, diamonds, hexagons,
rounded rectangles, parallelograms and trapezoids), the node is a
freeform with the same outline and the label inside. The lightning bolt,
the horizontal cylinder and stacked documents are never presets. A
subroutine, stored data or display is a preset only when its label fits
between the preset’s inner lines. All the others are drawn from their
exact outline. The README lists a verdict for each type. The page “Known
differences”
([`vignette("known-differences")`](https://vorpalvorpal.github.io/mermaid2drawML/articles/known-differences.md))
lists what else comes out differently from Mermaid’s drawing, and why.

Beyond shapes and text, these are carried over:

- **Text transparency** is written as Word text-fill transparency (Word
  2010 and later).
- **Gradients** on fills and lines, linear and radial, become Word
  gradient fills. Sankey bands keep their colour ramp. Word’s radial
  gradient only approximates SVG’s. A two-colour linear gradient gets a
  middle stop, so Word blends it as the browser does.
- **Hyperlinks** (`click X href`; only `http`, `https` and `mailto`).
  `links = "shape"` (default) makes the shape the click target and needs
  a relationship in the document, which
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
  registers. `links = "field"` wraps the text in a `HYPERLINK` field,
  which is self-contained but links only shapes that hold text; a linked
  shape with no text gets no link, and nothing tells you.
  `links = "none"` leaves links out.
- **Pictures**: image nodes and images in labels are embedded when the
  browser could read them. A remote image needs network access at render
  time; otherwise it is left out with a `mermaid2drawml_unsupported`
  warning. `embed_images = FALSE` leaves pictures out.
- **Icons**: `fa:`, `fas:`, `far:`, `fab:` and `logos:` icons and icon
  nodes are editable shapes. They need the icon packs that
  [`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
  installs; without them Mermaid draws a placeholder.
- **Maths**: a formula written between `$$` in a label (`$$x^2$$`)
  becomes a Word equation you can click and edit, with Word’s own
  fractions, roots, powers, sums and matrices. Word sets a formula a
  little larger than the browser does, so a text box holding one is
  written taller. A formula Word cannot be given is written as plain
  text, with a `mermaid2drawml_unsupported` warning.
- **Hand-drawn look**: hatching becomes a Word pattern fill in the
  hatch’s direction and colour, light or dark and, for a dense hatch,
  over a lighter background, to match how much of the shape the strokes
  cover. It is an approximation: Word’s pattern, not Mermaid’s strokes.
- **Dashes and corners** keep Mermaid’s own dash lengths, line ends
  (butt, round or square) and corner joins (mitre, round or bevel).

## What comes out

Each thing Mermaid drew is one Word object you can select, move and
edit. The names show in Word’s Selection Pane:

| Name | What it is |
|----|----|
| `mermaid:diagram` | the drawing itself (its name in Word’s properties) |
| `mermaid:frame` | an invisible rectangle as large as the drawing, the first shape; it keeps Word from displacing text and shapes, so leave it |
| `mermaid:node:<id>` | a node: one shape, or a group of its parts |
| `mermaid:subgraph:<id>` | a group holding the subgraph’s background and members |
| `mermaid:subgraph_bg:<id>` | the background shape of a subgraph |
| `mermaid:edge:<a>-<b>` | the line of an edge from node `a` to node `b` |
| `mermaid:edge_label:<a>:<b>` | that edge’s label |
| `mermaid:edge_group:<a>-<b>` | an edge grouped with its marker shapes |
| `mermaid:edge_group:<kind>:<id or class>` | the same for a line that is not a flowchart-style edge, such as `mermaid:edge_group:line:msg` |
| `mermaid:marker:<marker id>` | a line end Word has no end for |
| `mermaid:group:<id or class>` | parts Mermaid drew inside one element: a legend entry, an actor |
| `mermaid:icon:<node id>` | an icon, kept apart from its node’s outline (`mermaid:icon:icon` when it belongs to none) |
| `mermaid:<kind>[:<id or first class>]` | any other item: `kind` is `shape`, `line`, `text` or `image`, in every diagram type. The tag is the element’s id, else its first class, else nothing |

Group names are unique. When a group name would repeat, the later ones
end in `#2`, `#3` and so on, in the order they come in the drawing.
Other names may repeat.

Names come from Mermaid’s own node and edge data. Block and sankey
diagrams have none, so their shapes are named generically
(`mermaid:shape`, `mermaid:group:…`) rather than `mermaid:node:…`. A
lined cylinder’s second arc is a line of its own named `mermaid:shape`.
A node Word has no true preset for (a lightning bolt, a horizontal
cylinder, stacked documents, and a subroutine, stored data or display
whose label is too wide for the preset) is drawn from Mermaid’s outline.

Line ends are Word’s own arrow heads where Word has the figure, sized
from Mermaid’s marker and reaching the node. Ends Word cannot draw
(crow’s feet, hollow triangles and diamonds, crosses, sequence numbers,
a circle or diamond larger than Word’s largest end) are small shapes
grouped with their line. So is a marker with a fixed angle, and a marker
on a line of no length, because a Word line end always follows its line.
Boxes crossed by dividers (class, requirement and ER boxes) are stacks
of rectangles, one per compartment.

Text sits inside its shape: click a box and type. Each label keeps
Mermaid’s own line breaks, one paragraph per line (a long label Mermaid
wrapped itself included), and is never re-wrapped; the paragraph is
aligned as Mermaid drew it (a title stays centred, member lists stay
left) and moved with the text box’s insets where it was off centre. Text
that belongs to no shape, such as an axis title, is a text box of its
own, and so is a label wider than its shape (see the limits below).

To restyle the result, pass these to
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
or
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md):

- `word_font_family` sets one font for all text (formulas stay in
  Cambria Math), and `font_scale` multiplies every text size. Shapes do
  not grow with the text, so with `font_scale` above 1, or a font wider
  than Mermaid’s, labels can leave their shapes;
- `max_scale` lets a small diagram grow to fill the page (`Inf`);
- `links` and `embed_images` say what happens to links and pictures;
- `min_stroke_pt` sets the thinnest line drawn;
- `mermaid_config` passes Mermaid’s own configuration, such as
  `list(theme = "forest")`;
- `alt_text` sets the drawing’s alternative text.

``` r

diagram <- mermaid_to_word(
  "classDiagram\n  class Animal {\n    +String name\n    +eat() void\n  }",
  word_font_family = "Calibri",
  font_scale = 0.9,
  min_stroke_pt = 1,
  alt_text = "The Animal class"
)
```

## Building documents yourself

[`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)
and
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
return `links` (`rel_id`, `url`) and `images` (`rel_id`, `bytes`) beside
`xml` and `next_id`. The XML refers to them by placeholder ids, so when
they have rows the XML alone is not complete. Either:

- use
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md),
  which adds them and gives a complete document;
- pass `links = "field"` and `embed_images = FALSE` for self-contained
  XML, which
  [`officer::body_add_xml()`](https://davidgohel.github.io/officer/reference/body_add_xml.html)
  can insert as it is; or
- register the relationships yourself: save each image’s `bytes` as a
  PNG file and replace its `rel_id` in the XML by the file’s path, and
  add each link as an external hyperlink relationship of the document
  body (`officer::docx_body_relationship(doc)$add()`), replacing its
  `rel_id` by that relationship’s id.
  [`?build_diagram_xml`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)
  gives the details.

The multi-diagram example above uses
[`officer::body_add_xml()`](https://davidgohel.github.io/officer/reference/body_add_xml.html)
directly, so it passes `links = "field"` and `embed_images = FALSE`.
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
picks a free id itself.

## Not supported or deferred

- **Glued edges** (a moved node dragging its edges along) are deferred,
  and may be rejected. Word reroutes only its own preset connectors on a
  drawing canvas. Using them would mean giving up Mermaid’s edge routes
  and the group that holds a diagram together. They are not planned
  unless a workable form is found. Until then, groups keep a node’s
  parts together; move groups.
- **A browser kept alive between calls** is deferred. Rendering several
  diagrams in one call is the supported way to save launches.
- **Re-wrapping text.** Labels keep Mermaid’s line breaks.
- **Small arrowheads.** Word cannot draw a line end under 4 pt, so on a
  diagram scaled far down the arrowheads look large.
- **A label that is a separate text box** (one wider than its figure) is
  grouped with its shape, so it moves with the figure only when you move
  the group, not the shape alone.
- **Text wider than its shape’s text area.** Word sets a shape’s text in
  the shape’s text area, which for a circle, diamond, hexagon, rounded
  rectangle, parallelogram or trapezoid is narrower than the shape. A
  label that fits the shape’s box but not that area makes the figure a
  freeform (the same outline, drawn as custom geometry) with the label
  inside. Only a label wider than the figure is still a separate text
  box, grouped with its shape.
- **Links in PDF.** Shape links (`links = "shape"`) do not survive
  Word’s export to PDF. Field links (`links = "field"`) do.
- **A landscape diagram at the end of a document** is followed by an
  empty portrait page: that is how a section change at the end of a
  document behaves. To avoid it, make the whole document landscape with
  [`officer::body_set_default_section()`](https://davidgohel.github.io/officer/reference/body_set_default_section.html).
- **See-through gradients.** Word draws gradient colours opaque, so a
  gradient’s transparency is flattened against white, and the gradient
  is drawn beneath the shapes beside it.

## Known differences

Where Word’s drawing differs from Mermaid’s, and why, is on its own
page:
[`vignette("known-differences")`](https://vorpalvorpal.github.io/mermaid2drawML/articles/known-differences.md).
