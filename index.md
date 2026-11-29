# mermaid2drawml

mermaid2drawml converts [Mermaid](https://mermaid.js.org/) diagrams into
Microsoft Word shapes you can edit. Unlike a picture, the result can be
selected, moved, restyled and relabelled inside Word, and each label
sits inside its shape.

Mermaid lays out and draws the diagram in a headless browser. The
browser reports every shape it drew, with its computed colours, line
styles, fonts and text layout, so the Word drawing matches what you see
in a browser, including themes, `classDef`, `style` and `linkStyle`.
Diagrams go into documents through
[officer](https://davidgohel.github.io/officer/).

Full documentation is at
<https://vorpalvorpal.github.io/mermaid2drawML/>: the function
reference, a [getting-started
guide](https://vorpalvorpal.github.io/mermaid2drawML/articles/mermaid2drawml.html),
the list of [known differences from
Mermaid](https://vorpalvorpal.github.io/mermaid2drawML/articles/known-differences.html)
and the [change
log](https://vorpalvorpal.github.io/mermaid2drawML/news/).

## Setup

The package needs Node.js (\>= 18) and npm. After installing it, run
this once to install the Node.js packages:

``` r

mermaid2drawml::setup_mermaid2drawml()
```

The packages include the Font Awesome and logo icon packs Mermaid needs
to draw icons, and the tidy-tree layout for mindmaps. If you are
upgrading from an earlier version, run
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
again: without the icon packs, Mermaid draws a placeholder instead of an
icon, and `layout: tidy-tree` is not available. Rendering stops with a
`mermaid2drawml_setup` error when the installed packages do not match
the ones this version pins.

## Usage

``` r

library(officer)
library(mermaid2drawml)

read_docx() |>
  body_add_mermaid("flowchart LR\n  A[Input] --> B[Transform] --> C[Output]") |>
  print(target = "diagram.docx")
```

[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
returns the DrawingML XML (`xml`), a table of what was drawn
(`scene$items`, one row per Word shape), and the hyperlinks and pictures
the XML refers to (`links`, `images`). The vignette [Getting
started](https://vorpalvorpal.github.io/mermaid2drawML/articles/mermaid2drawml.html)
([`vignette("mermaid2drawml")`](https://vorpalvorpal.github.io/mermaid2drawML/articles/mermaid2drawml.md))
covers sizing, fonts, R Markdown, several diagrams in one document,
handling problems, and building documents yourself.

## Diagram types

Every type Mermaid draws is converted.

Good:

- **flowchart**: all node shapes (a Word preset where Word has the same
  figure and the label fits it, a freeform with the same outline where
  the label fits the box but not the preset’s text area, otherwise the
  exact outline), all edge kinds, subgraphs, `classDef` / `style` /
  `linkStyle`, markdown labels, the ELK layout and the hand-drawn look
  (hatching is an approximation; see below).
- **sequence**, **gantt**, **state**, **gitGraph**, **journey**,
  **block**, **packet**, **radar**, **treemap**, **xychart**. Block
  diagrams have no node data, so their shapes have generic names.

Good, with caveats:

- **class**: each box is a stack of compartments (title, attributes,
  methods) holding their text; UML line ends (hollow triangles,
  diamonds) are small shapes grouped with their line.
- **ER**: each entity is a name compartment over a body compartment; the
  attribute cells are separate texts, grouped with their entity; crow’s
  feet are small shapes.
- **requirement**: each box is two compartments holding their text; the
  “contains” end is a small shape.
- **pie**: slices are drawn from their outline; the title, legend and
  slice labels are text boxes of their own.
- **quadrant**: point and axis labels are text boxes of their own.
- **timeline**, **mindmap**: most boxes are drawn from their outline
  rather than a Word preset.
- **kanban**: a card with several texts keeps them as separate text
  boxes.
- **sankey**: links keep their colour ramp as a gradient. Shapes have
  generic names, as the diagram has no node data.
- **architecture**: icons are editable shapes, but need the icon packs
  that
  [`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
  installs.
- **C4**: person images are embedded as pictures when the browser could
  read them, and the texts of a box are separate text boxes over it.

## Also supported

- **Text transparency.** Text that is not opaque (a colour with alpha,
  or text under an element with opacity, such as Gantt axis ticks) is
  written as Word text-fill transparency. Word 2010 and later show it.
- **Gradients.** Gradients on fills and lines, linear and radial, become
  Word gradient fills. Sankey bands keep their colour ramp. A two-colour
  linear gradient gets a middle stop, so Word blends it as the browser
  does. Word’s radial gradient only approximates SVG’s, so a radial one
  can look a little different.
- **Hyperlinks.** `click X href` links are carried over. Only `http`,
  `https` and `mailto` targets are kept. `links = "shape"` (the default)
  makes the shape the click target; it needs a relationship in the
  document, which
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
  registers. `links = "field"` wraps the text in a `HYPERLINK` field
  instead; it is self-contained XML, but links only shapes that hold
  text. `links = "none"` leaves links out.
- **Pictures.** Image nodes and images in labels are embedded as
  pictures when the browser could read them. A remote image needs
  network access at render time; if it could not be read, it is left out
  with a `mermaid2drawml_unsupported` warning. `embed_images = FALSE`
  leaves all pictures out, with the same warning when the diagram has
  any.
- **Icons.** `fa:`, `fas:`, `far:`, `fab:` and `logos:` icons and icon
  nodes are drawn as editable shapes named `mermaid:icon:<node id>`.
  This needs the icon packs that
  [`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
  installs; without them Mermaid draws a placeholder.
- **Maths.** A formula written between `$$` in a label (`$$x^2$$`)
  becomes a Word equation you can click and edit, with Word’s own
  fractions, roots, powers, sums and matrices. Word sets a formula a
  little larger than the browser does, so a text box holding one is
  written taller. A formula Word cannot be given is written as plain
  text, with a `mermaid2drawml_unsupported` warning.
- **Hand-drawn look.** Hatching becomes a Word pattern fill in the
  hatch’s direction and colour, light or dark and, for a dense hatch,
  over a lighter background, to match how much of the shape the strokes
  cover. It is an approximation: Word’s pattern, not Mermaid’s strokes.
- **Dashes and corners.** Dashed lines keep Mermaid’s own dash lengths,
  and lines keep their line ends (butt, round or square) and corner
  joins (mitre, round or bevel).

## Several diagrams

Starting Node and Chrome dominates the time one render takes (a few
seconds). Give
[`render_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/render_mermaid.md)
or
[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
a list of diagrams and they are rendered in one launch, so N diagrams
cost about one launch instead of N. A character vector is still one
diagram. A diagram that fails leaves its condition in its slot of the
result.
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
takes a list too: it adds the diagrams in order, each as a single call
would. If one of them failed to render, it stops with that diagram’s
error, which names its position (“diagram 2 of 3”), before it adds
anything. The `timeout` is for each diagram.

``` r

ds <- mermaid_to_word(list("pie\n  \"a\" : 1", "flowchart LR\n  A --> B"))
```

## Building documents yourself

[`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
and
[`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)
return `links` (`rel_id`, `url`) and `images` (`rel_id`, `bytes`) beside
`xml` and `next_id`. The XML refers to them by placeholder ids, so when
they have rows the XML alone is not complete. Either:

- use
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md),
  which adds them and gives a complete document;
- pass `links = "field"` and `embed_images = FALSE` for self-contained
  XML; or
- register the relationships yourself (see
  [`?build_diagram_xml`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)).

## Known differences

Word draws some things differently from the browser. The most visible:

- A label wider than its figure is a separate text box grouped with it,
  so move the group, not the shape.
- Line ends Word cannot draw are small shapes grouped with their line.
- Gradients with transparency are flattened against white.

The vignette [Known differences from
Mermaid](https://vorpalvorpal.github.io/mermaid2drawML/articles/known-differences.html)
([`vignette("known-differences")`](https://vorpalvorpal.github.io/mermaid2drawML/articles/known-differences.md))
lists them all, with the reason for each and what you can do.

## Page size

Page sizes are A4. The default space for a diagram is A4 portrait with 1
inch margins, and a section the package adds (for a landscape diagram or
`page_margins_in`) is A4. For another page, such as Letter, pass
`page_width_in` and `page_height_in`. The [Getting
started](https://vorpalvorpal.github.io/mermaid2drawML/articles/mermaid2drawml.html#fitting-the-page)
vignette has the details.

## Not supported or deferred

- **Glued edges** (a moved node dragging its edges along) are deferred,
  and may be rejected. Word reroutes only its own preset connectors on a
  drawing canvas. Using them would mean giving up Mermaid’s edge routes
  and the group that holds a diagram together. They are not planned
  unless a workable form is found. Until then, grouping keeps a node
  with its parts, so move groups.
- **A browser kept alive between calls** is deferred. Rendering several
  diagrams in one call is the supported way to save launches.
- **Re-wrapping text.** Labels keep Mermaid’s line breaks, one paragraph
  per line, including where Mermaid wrapped a long label itself; Word
  does not re-wrap them.
- **Small arrowheads.** Word cannot draw a line end under 4 pt, so on a
  diagram scaled far down the arrowheads look large.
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
