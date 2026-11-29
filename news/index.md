# Changelog

## mermaid2drawml 0.3.1

Text now sits where Mermaid drew it, with fewer separate text boxes, and
lines, paint and shapes follow Mermaid more closely.

### Setup

After upgrading, run
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
again. This version installs two more Node.js packages,
`@iconify-json/logos` (the logo icons) and
`@mermaid-js/layout-tidy-tree` (the mindmap layout). Rendering stops
with a `mermaid2drawml_setup` error until the installed packages match
the pinned ones.

### New features

- Maths in labels (`$$x^2$$`) is a Word equation, not flat text:
  fractions, roots, powers, subscripts, sums, integrals, brackets,
  matrices, accents and braces keep their shape, and you can edit them
  in Word. Equations are set in Cambria Math; `word_font_family` does
  not apply to them. A formula that cannot be converted is written as
  plain text, with a `mermaid2drawml_unsupported` warning (tag
  `"math"`). Word sets a formula wider and taller than the browser does,
  so a text box holding one is written taller, and a text with a formula
  uses automatic line spacing. A tight background, such as an edge label
  or a note, that holds a formula keeps Mermaid’s size, with the formula
  in a text box over it.

- `logos:` icons (such as `logos:aws-lambda`) are drawn in architecture
  diagrams, and `layout: tidy-tree` works for mindmaps.

- A new vignette, “Known differences from Mermaid”, lists what Word
  draws differently from the browser, and why. The main vignette has new
  sections on fitting the page and on using the package in R Markdown.

### Fixes for Word

- A label that is too wide for Word’s text area in a circle, diamond,
  hexagon, rounded rectangle, parallelogram or trapezoid, but fits the
  figure’s box, now stays inside the figure. The figure is written as a
  freeform with the same outline, so you can still click it and edit the
  label. Only a label wider than the figure is a separate text box.

- Titles, tight labels and about fifty whole drawings that Word
  displaced by Mermaid’s padding (a timeline’s title lay on its first
  boxes) are in place. Every drawing now begins with an invisible
  rectangle named `mermaid:frame` as large as the drawing, which fixes
  this. Leave it where it is. It takes one shape id, so the `next_id` of
  a diagram is one higher. A drawing now takes its full declared size.

- Lines of a centred label are indented to where the browser drew them.
  Mermaid wraps a long label with a trailing space that the browser
  centres and Word does not, which left wrapped lines slightly off
  centre. Free text that is centred or right-aligned keeps its place
  when Word sets the text wider than the browser measured it (a replaced
  font, or C4 labels): the box is written wider, about the same centre
  or right edge, instead of letting the text drift to the right.

- Text is as wide as Mermaid’s at any page scale. Word takes font sizes
  in half points, so on a shrunk diagram labels came out several per
  cent narrower; the size is now the nearest half point and letter
  spacing makes up the difference. Text that Mermaid squeezed or
  stretched to a fixed length, such as the C4 `<<person>>` labels, gets
  the same letter spacing, taken from the row’s natural width.

- A label is no longer hidden under a bar or a point drawn over its
  shape (a Gantt label under its task bar or milestone, a quadrant
  chart’s point over its label). Such a label is its own text box, drawn
  on top.

- A note or card of several lines that share a left (or right) edge is
  left- (or right-) aligned in Word, as in Mermaid, instead of centred.
  A label 3 or 4 px off the centre of a full-width shape (a lined
  rectangle’s label beside its line) is no longer taken as centred.

- The arrow on a sequence diagram’s `control` participant is drawn. A
  marker on a line of no length, or turned by a fixed angle, is now
  drawn as shapes instead of a Word line end that could not show it.

- Kanban cards (and any nodes) that share an id each keep their own
  column rather than all taking the first card’s.

- The gap Mermaid leaves for an inline icon in a label
  (`A fa:fa-camera-retro perhaps?`) is kept, so the icon no longer sits
  on the word before it.

- ZenUML frames keep their colours: the dark outline and the white box a
  pixel inside it are two shapes, not one dark shape that hid everything
  on it.

- Subroutines in block diagrams, cylinders in sequence diagrams and
  other outlines that cross themselves are filled whole. Word fills one
  outline by the even-odd rule and left the doubly covered parts empty;
  such a shape is now written as one outline per loop.

- A failed diagram in a list given to
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
  keeps its class and its fields (`mermaid_message`, `timeout`) in the
  error that stops the call, so a handler that reads `e$mermaid_message`
  gets the message. The error still names the diagram (“diagram 2 of 3”)
  and nothing is added.

### Changes in how figures are drawn

- Dashed lines keep Mermaid’s own dash lengths (they were Word’s nearest
  preset, which could be several times too long on a shrunk diagram).
  Lines keep their round or square ends, and corners keep their join:
  thick square borders are no longer rounded at the outer corners.

- A two-colour gradient blends as it does in the browser (Word blended
  it differently): it gets a middle stop.

- The class diagram’s dependency arrow is a filled barb, as in Mermaid.

- The hand-drawn look’s hatching follows how dense it is: a dense hatch
  is no longer almost white under light text.

- Edge label backgrounds are no longer made nearly opaque by a
  transparent box around the label, and a see-through gradient that is
  one colour is painted beneath the shapes beside it, as other
  see-through gradients are.

- Three figures are no longer Word presets, because the preset is a
  different or mis-sized figure: the lightning bolt (mirrored), the
  horizontal cylinder (a cap a third of the width that runs through the
  label) and stacked documents (back sheets offset so far that the label
  meets the front sheet’s edge). They are drawn from Mermaid’s outline.
  A subroutine, stored data or display figure keeps its preset only when
  its label fits the text area between the preset’s fixed inner lines,
  and is otherwise drawn from the outline too.

- The lined cylinder keeps its second line, and cylinder labels sit
  where Mermaid put them (they were about 9 px too high), with the cap
  as deep as Mermaid’s.

## mermaid2drawml 0.3.0

After upgrading, run
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
again. It installs the icon packs Mermaid needs to draw icons, and
rendering asks for it when the installed Node.js packages do not match
the pinned ones.

### New features

- Any Mermaid diagram type is converted, not only flowcharts: sequence,
  class, state, entity-relationship, Gantt, pie, mind map, timeline, XY
  and quadrant charts and the others all come out as editable Word
  shapes.

- Colours, line widths, dashes and fonts come from the styles the
  browser computed, so themes, `classDef`, `style` and `linkStyle` are
  honoured: named colours such as `fill:lightblue`, `fill:none`,
  transparency, subgraph theme fills, and per-node stroke width and font
  size.

- Text transparency is kept: transparent text (a colour with alpha, or
  text under an element with opacity, such as Gantt axis ticks) is
  written as Word text-fill transparency, shown by Word 2010 and later.

- Gradient fills and lines (Sankey links, gradients from `classDef`) are
  Word gradient fills, linear or radial, running the way the SVG ran
  them. Word’s radial gradient only approximates SVG’s.

- Hyperlinks (`click X href`; `http`, `https` and `mailto` only) are
  carried over. With `links = "shape"` (the default) the shape is the
  click target. With `links = "field"` the text sits in a `HYPERLINK`
  field, which needs nothing outside the XML but links only shapes that
  hold text. `links = "none"` leaves links out.

- Pictures are embedded: image nodes, C4 persons and images in labels,
  when the browser could read them. A remote image needs network access
  at render time. A picture that could not be read, or any picture with
  `embed_images = FALSE`, is left out with a
  `mermaid2drawml_unsupported` warning. A picture Mermaid fits or crops
  to its box comes already fitted, so Word shows it as the browser did.
  An image node whose picture cannot be loaded is drawn without it, with
  a warning; the diagram no longer fails.

- Icons (`fa:`, `fas:`, `far:` and `fab:` icons, icon nodes,
  architecture service icons) are editable shapes named
  `mermaid:icon:<node id>`, grouped inside their node and no longer
  changing the node’s outline or colours. They need the icon packs
  installed by
  [`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md);
  without them Mermaid draws a placeholder.

- The hand-drawn look’s hatching is a Word pattern fill in the hatch’s
  direction and colour, instead of a flat fill. It is an approximation:
  Word’s pattern, not Mermaid’s strokes.

- Several diagrams can render in one launch of Node and Chrome, which is
  most of the time a single render takes (a few seconds): give
  [`render_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/render_mermaid.md)
  or
  [`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
  a list of sources. A list of N diagrams costs about one launch instead
  of N. A character vector is still one diagram. The result is a list; a
  diagram that fails holds its error condition in its slot, and
  [`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
  numbers each diagram’s shapes on from the previous one’s `next_id`.
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
  takes a list too.

- Labels sit inside their shapes with Mermaid’s own line breaks and are
  never re-wrapped by Word. Each line is a paragraph, including the
  lines of a long label that Mermaid wrapped itself. This replaces the
  separate text-overlay shapes of earlier versions: click a box and edit
  its label. Titles and other centred labels stay centred when edited;
  member lists stay left-aligned.

- Node outlines use Mermaid’s own stroke width. Lines thinner than 0.75
  pt are drawn at 0.75 pt so that they stay visible; the new
  `min_stroke_pt` argument sets that floor. On a diagram shrunk to fit
  the page, the other lines are thickened with the thinnest, so they
  keep their proportions, but none is thickened beyond twice the floor
  or its width at Mermaid’s own size.

- Shapes Word has no preset for (double circle, lined and tagged
  documents, odd and flag shapes, stacked rectangles and others) are
  drawn from their real outline. Inverted trapezoids and the other
  shapes that needed a vertical flip are drawn the same way, so their
  text is no longer upside down. Simple paths become Word presets:
  circles, rounded rectangles, straight lines, and the four-line frames
  of sequence diagrams as rectangles.

- Boxes of class, ER, state and requirement diagrams are one shape each.
  Class and requirement boxes are stacks of compartments (title,
  attributes, methods), each holding its own text.

- Line ends reach their nodes and take the size of Mermaid’s markers.
  Markers Word has no line end for (crow’s feet, hollow triangles and
  diamonds, crosses, sequence numbers, and circles or diamonds larger
  than Word’s largest end) are small shapes grouped with their line. A
  mark Mermaid draws from several parts (a legend entry, an actor) is
  one group.

- Shape names: nodes, subgraphs, edges and edge labels are named from
  Mermaid’s own node and edge data (`mermaid:node:<id>`,
  `mermaid:subgraph:<id>`, `mermaid:edge:<a>-<b>`,
  `mermaid:edge_label:<a>:<b>`), and composite states have their
  subgraph names. Block and sankey diagrams have no such data, so their
  shapes are named generically (`mermaid:shape`, `mermaid:group:...`).
  Icons are `mermaid:icon:<id>` and pictures `mermaid:image[:<id>]`.

- The drawing’s alternative text comes from the diagram’s `accTitle` /
  `accDescr`, or from the new `alt_text` argument. Line breaks and tabs
  in it are kept.

- A Mermaid syntax error reports Mermaid’s own message.

### Fixes for Word

These come from opening the output in Microsoft Word.

- A diagram with a hexagon no longer stops the document opening.

- Shapes keep their size: Word no longer widens a shape to its text. A
  label that does not fit its shape’s text area is a text box of its
  own, grouped with the shape.

- Text is kerned as the browser kerns it, so a label is no wider in Word
  than Mermaid measured it.

- The lines of a label are as far apart as Mermaid set them.

- Arrowheads are the size Mermaid drew them, as near as Word’s three
  sizes allow.

- A hand-drawn edge has one arrowhead, not one per stroke.

- Lines keep their widths relative to each other on a diagram scaled
  down.

- Gradients with transparent stops (Sankey links) no longer hide what is
  under them.

- [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
  takes a list of diagrams and renders them in one launch.

### Interface changes

- [`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
  returns `scene` (what was drawn, one row per Word shape in
  `scene$items`) and `type` instead of `svg_data` and `ast`, and also
  `links` and `images`. Its print method shows the diagram type, the
  number of shapes and the ids used.

- [`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)
  and
  [`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
  return `links` (`rel_id`, `url`) and `images` (`rel_id`, `bytes`)
  beside `xml` and `next_id`. The XML refers to them by placeholder ids,
  so when they have rows it is not complete on its own. Use
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md),
  which adds them to the document; or pass `links = "field"` and
  `embed_images = FALSE` for self-contained XML; or register the
  relationships yourself (see
  [`?build_diagram_xml`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)).

- [`render_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/render_mermaid.md)
  returns a `mermaid_render` object (the shapes the browser drew, with
  Mermaid’s node and edge data) instead of SVG text. The SVG is kept
  only with `render_mermaid(svg = TRUE)`, for looking at a diagram whose
  conversion seems wrong.

- `render_mermaid(timeout = )` limits the whole render, Node and Chrome
  start-up included.

- `max_scale`, `page_width_in` and `page_height_in` are named arguments
  of
  [`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
  and
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md).
  Passing them by name through `...` still works.

- [`mermaid_to_word()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/mermaid_to_word.md)
  and
  [`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
  gain `mermaid_config`, a list of Mermaid configuration (for example
  `list(theme = "forest")`). An empty list sends no configuration;
  `NULL` members are kept as JSON `null`, and numbers keep their full
  precision.

- The package’s conditions are classed and carry data. A syntax error is
  `mermaid2drawml_syntax_error` with `mermaid_message`; a render that
  runs out of time is `mermaid2drawml_timeout` with `timeout` (seconds);
  any other failure of the bridge or browser is
  `mermaid2drawml_render_error`. The `mermaid2drawml_unsupported`
  warning has `tags` and the `mermaid2drawml_small_text` warning has
  `points`.

- [`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)
  no longer uses `ast`, `margin_in`, `default_fill`, `default_stroke`,
  `default_text_color` or `stroke_width_pt`; they are ignored with a
  warning. Any other unknown argument is an error.

- The Node.js packages are pinned and checked. `@mermaid-js/parser` is
  no longer needed, and the bridge script runs from the installed
  package, so it can never be out of date.

### Page layout

- A landscape or custom-margin diagram no longer changes the page size
  and margins of the pages before it: the earlier content is closed in
  its own section first.

- `orientation = "auto"` turns the page landscape only when the diagram
  is wide and also too wide for a portrait page at the size it is drawn
  (`max_scale` included). With `page_width_in` or `page_height_in`
  given, the diagram is fitted to that space and the page stays
  portrait.

- `page_margins_in` is validated; a bad value is an error instead of
  being silently ignored.

### Fixes

- A hand-drawn node with no fill (`fill:none`, `fill:transparent`) keeps
  its outline instead of being taken for a hatched node.

- `render_mermaid(timeout =)` is per diagram: a list of diagrams is
  allowed that many seconds for each.

- [`build_diagram_xml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/build_diagram_xml.md)
  takes `NULL` for `page_width_in` and `page_height_in` as the default,
  and a value that is not one finite positive number is an error naming
  the argument.

- The warnings for an old Node.js and an incomplete installation have
  the classes `mermaid2drawml_old_node` and
  `mermaid2drawml_incomplete_setup`.

- Cylinders have their true height. The horizontal (`h-cyl`) and lined
  (`lin-cyl`) cylinders are no longer swapped.

- Literal `*` and `_` in labels are kept, and edges to node ids that
  contain underscores are no longer lost.

- A line that repeats its last point, or a curve whose end control point
  sits on its end, gets its arrowhead pointing along the line, as in
  SVG.

- Diagrams larger than about 225 000 px no longer lose their positions
  and sizes (they overflowed 32-bit integers). A coordinate that is not
  a finite number is an error naming the shape.

- Figures a few pixels across (a 3 px diamond or pentagon) are no longer
  taken for ellipses, and a rectangle with only one corner radius is no
  longer rounded.

- A stray moveto at the end of a path no longer stretches its bounding
  box.

- The bridge’s output is read as UTF-8 on every platform, so non-ASCII
  labels survive on Windows.

### Performance

- Building the drawing is about 3.5 times faster and writing the
  DrawingML about twice as fast. Large diagrams are no longer slow: a
  diagram of 2000 grouped marks took over two minutes and now takes
  seconds.

### Not supported or deferred

- Glued edges (a moved node dragging its edges along) are deferred, and
  may be rejected. Word reroutes only its own preset connectors on a
  drawing canvas; using them would mean giving up Mermaid’s edge routes
  and the group that holds a diagram together. Not planned unless a
  workable form is found.

- A browser kept alive between calls is deferred. Rendering several
  diagrams in one call is the supported way to save launches.

- Text is not re-wrapped: labels keep Mermaid’s line breaks.

- Word cannot draw an arrowhead under 4 pt, so on a diagram scaled far
  down the arrowheads look large.

- A label that does not fit its shape’s text area (a circle’s, diamond’s
  or hexagon’s is narrower than the shape) is a separate text box
  grouped with the shape.

- Shape links (`links = "shape"`) do not survive Word’s export to PDF;
  field links (`links = "field"`) do.

- A landscape diagram that ends a document is followed by an empty
  portrait page. To avoid it, make the whole document landscape with
  [`officer::body_set_default_section()`](https://davidgohel.github.io/officer/reference/body_set_default_section.html).

- Gradient transparency is flattened against white, since Word draws
  gradient colours opaque.
