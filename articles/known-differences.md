# Known differences from Mermaid

mermaid2drawml rebuilds what Mermaid drew in the browser as Word shapes.
Most diagrams come out the same. Some things cannot: Word has its own
shapes, line ends, text layout and paint, and a few of Mermaid’s own
faults come along too.

This page lists the differences that are known. Use it to decide whether
a difference you see is expected. Each entry says what happens, why, and
what you can do about it, if anything.

“Why” is one of three things:

- **Word**: Word cannot draw it the way the browser does.
- **Choice**: the package does it this way on purpose.
- **Mermaid**: Mermaid itself draws it this way.

The list comes from converting all 441 figures of the Mermaid 11.13.0
documentation and comparing each with Word’s drawing of it. 438
converted; the other 3 are broken examples that Mermaid itself refuses.

## Text

**Widths are within about 1 % of Mermaid’s.** The package asks Word to
kern the text, as the browser does. Word takes font sizes in half
points, so each size is rounded to the nearest half point and character
spacing makes up the rest. Why: Word. Nothing to do.

**Another font changes the widths.** With `word_font_family` the text is
set in a font Mermaid did not measure, so it is wider or narrower than
Mermaid planned. A label that no longer fits its shape becomes a
separate text box, grouped with the shape. Why: choice (you asked for
the font). Use `font_scale` below 1 to make room, or leave
`word_font_family` out.

**With `font_scale` above 1, labels can leave their shapes.** The shapes
keep their size when the text grows. Why: choice. Use `font_scale` of 1
or less, or edit the shapes in Word.

**Labels are never re-wrapped.** Each label keeps Mermaid’s line breaks,
one paragraph per line, including where Mermaid wrapped a long label
itself. If you edit a label in Word, Word does not wrap it again for
you. Why: choice, so that the drawing matches Mermaid’s.

**Text that Mermaid cut off is shown whole.** Where the browser clips
text at its frame, Word shows all of it, because the package ignores
clip paths. In the Mermaid documentation this shows on long ZenUML
comments, and on a Gantt chart narrower than its labels. Why: choice;
the package draws each text whole. Shorten the text, or give the diagram
more room in Mermaid.

**Some symbols come out as colour emoji.** A character that has both a
text form and an emoji form (a heart, a tick, a warning sign) can be a
plain glyph in the browser and a colour emoji in Word, or the other way
round. Why: Word and the browser each choose their own fallback font for
a character the label’s font lacks. Nothing to do from the package; in
Word you can set the character in a font that has it.

**Text on a diagram scaled far down is small.** A diagram too large for
the page is shrunk, and its text shrinks with it. When most of the text
comes out below 7 pt you get a `mermaid2drawml_small_text` warning. Why:
choice, so the diagram keeps its proportions. Use a landscape page,
smaller margins, or split the diagram.

## Shapes and presets

**A node is a Word preset where the preset shows the figure.** A preset
is one of Word’s own shapes (rectangle, diamond, cylinder and so on),
which you can restyle and resize like any Word shape. Where the preset
would show a different figure, the node is drawn from Mermaid’s outline
instead (“freeform”). Why: choice.

**Some presets are never used.** The lightning bolt, the horizontal
cylinder and stacked documents are always drawn from Mermaid’s outline.
Word’s versions are a different figure, or run their lines through the
label. Why: Word.

**Some presets are used only when the label fits.** Subroutine, stored
data and display have inner lines that Word fixes in place. When the
label is wider than the space between them, the node is drawn from
Mermaid’s outline. Why: Word.

**A label that misses the preset’s text area makes the figure a
freeform.** Word sets a shape’s text in a text area that, for a circle,
diamond, hexagon, rounded rectangle, parallelogram or trapezoid, is
narrower than the shape. When the label fits the shape’s box but not
that area, the figure is drawn with the same outline as custom geometry,
with the label inside. It looks the same and you can still click it and
edit the label. Why: Word.

**A label wider than its figure is a separate text box.** It sits over
the shape and is grouped with it. Moving the shape alone leaves the text
behind; move the group, which moves both. Why: Word would otherwise
widen the shape to fit the text.

**Word shades the top of a cylinder.** Word draws the top face of its
cylinder preset in a lighter tone of the fill, where Mermaid’s is one
flat colour. Why: Word.

**A few presets look a little different.** Word draws these presets its
own way, and they are kept because they show the same figure: the paper
tape (Word’s wave is not Mermaid’s), the document, the manual input, the
internal storage (Word’s inner lines sit further in) and the cloud
(different bumps). Why: Word. If the exact outline matters, use another
shape in the diagram.

## Lines and arrowheads

**Arrowheads differ slightly in proportion.** Word has three sizes for
an arrowhead’s length and three for its width, each a multiple of the
line width, and nothing below 4 pt. The package picks the nearest. So
sequence diagram heads are a little longer and narrower than Mermaid’s,
and heads on thick edges are a little smaller beside their shaft. Why:
Word. Nothing to do.

**The class diagram’s open arrowhead is filled.** Mermaid draws the head
of an association or dependency as a heavy barb. Word’s nearest line end
is its filled “stealth” arrow. Why: Word.

**Arrowheads look large on a diagram scaled far down.** Word cannot draw
a line end under 4 pt. Why: Word. Use a larger page or split the
diagram.

**Some line ends are small shapes.** Where Word has no line end for
Mermaid’s marker (crow’s feet, hollow triangles and diamonds, crosses,
sequence numbers, a circle or diamond larger than Word’s largest end),
the marker is drawn as small shapes grouped with its line. A marker with
a fixed angle, or one on a line of no length (the arrow of a sequence
diagram’s control participant), is drawn this way too, because a Word
line end always follows its line. If you move the line on its own, the
marker stays behind; move the group. Why: Word.

**Thin lines are thicker.** No line is drawn thinner than
`min_stroke_pt` (0.75 pt by default), so that it stays visible. On a
diagram scaled down, the other lines are thickened in proportion, but
none to more than twice that floor. Why: choice. Change `min_stroke_pt`.

**Dashes are Mermaid’s own lengths.** They are written as Word custom
dashes, not Word’s preset dash styles, so they match Mermaid’s at any
size. Why: choice; Word’s presets are multiples of the line width and
came out too long on small diagrams.

**Animated edges are still.** Word has no animation. Why: Word.

## Colour, gradients and the hand-drawn look

**See-through gradients are flattened against white.** Word draws
gradient colours opaque. So the colour of a gradient with transparency
is blended with white, and the item is painted beneath the shapes beside
it. Crossing Sankey links therefore do not darken each other where they
cross, as they do in Mermaid. Why: Word.

**Radial gradients are approximate.** Word’s radial gradient is not the
same as SVG’s, so it can look a little different. Why: Word.

**The hand-drawn look is partly kept.** Mermaid’s hatched fills become
Word pattern fills in the hatch’s direction and colour, light or dark to
match how much of the shape the strokes cover. The outlines are clean,
not wobbly. Why: Word has no hand-drawn strokes. Nothing to do.

## Maths

**Formulas are Word equations.** A `$$…$$` formula becomes an equation
you can click and edit in Word. Word sets it in Cambria Math, so it can
be up to 12 % wider or a quarter taller than the browser’s. A label with
a formula uses Word’s automatic line spacing, so its lines may sit a
little further apart than Mermaid’s. Why: Word.

**`word_font_family` does not apply to formulas.** They stay in Cambria
Math. Why: Word sets equations in a maths font.

**A formula in a tight shape is a separate text box.** An edge label’s
background or a note that holds a formula keeps Mermaid’s size, and the
formula is a text box grouped with it. Move the group, not the shape.
Why: Word resizes a shape to the equation it holds.

**KaTeX’s legacy mode is not supported.** The package converts the
MathML that Mermaid puts in a label. Mermaid’s `forceLegacyMathML`
option has KaTeX draw the formula as HTML instead, which is not
converted to an equation. Why: choice. Leave the option out.

**Row breaks in `cases` and matrices need four backslashes.** In a
diagram, write `\\\\` between rows where LaTeX has `\\`. With two, the
rows run together on one line, in the browser as in Word. Why: Mermaid;
its Markdown step halves the backslashes before KaTeX sees them.

**A formula that cannot be converted is plain text.** You get a
`mermaid2drawml_unsupported` warning naming `"math"`. Why: choice, so
that the text is not lost.

## Pictures, icons and links

**Pictures must be readable when the diagram is rendered.** A remote
picture needs network access at that time. A picture the browser could
not read is left out, with a `mermaid2drawml_unsupported` warning. Why:
choice; a picture is embedded in the document when the diagram is made,
not linked.

**Icons need the icon packs.** Without the packs that
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
installs, Mermaid draws a placeholder instead of an icon. Why: Mermaid.
Run
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md).

**Shape links do not survive PDF export.** With `links = "shape"` (the
default) Word’s export to PDF drops the links. Field links
(`links = "field"`) survive, but they link only shapes that hold text. A
linked shape with no text gets no link, and nothing warns you. Why:
Word.

## Page layout

**The drawing is as large as Mermaid’s.** It includes Mermaid’s own
padding round the diagram, so there is some white space at its edges. A
diagram fitted to the full height of the page takes all of that height,
so a caption or paragraph you put with it moves to the next page. Why:
choice, so that everything sits where Mermaid put it. To keep a caption
on the same page, pass a smaller `page_height_in`.

**Every drawing holds an invisible frame.** Its first shape is an
invisible rectangle named `mermaid:frame`, as large as the drawing. It
keeps Word from moving the text and shapes off their places. Do not
delete it. Why: Word.

**Landscape and margin sections are always A4.**
[`body_add_mermaid()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/body_add_mermaid.md)
puts a landscape diagram, or one with `page_margins_in`, in a section it
gives an A4 page size, whatever size the rest of your document is. Why:
choice. For another page size, pass `page_width_in` and `page_height_in`
and keep the diagram in the portrait section.

**A landscape diagram at the end of a document is followed by an empty
portrait page.** That is how a section change at the end of a document
behaves. Why: Word. To avoid it, make the whole document landscape with
[`officer::body_set_default_section()`](https://davidgohel.github.io/officer/reference/body_set_default_section.html).

## Diagram types with their own quirks

- **Sequence**: arrowheads are a little longer and narrower than
  Mermaid’s.
- **Sankey**: crossing links do not darken each other (see gradients).
- **Flowchart**: some node shapes are drawn from Mermaid’s outline
  rather than a Word preset (see shapes and presets).
- **Architecture**: icons need the icon packs.

## Mermaid’s own faults are kept

The package reproduces what Mermaid drew. It does not correct it. So an
overlap in Mermaid’s drawing looks the same in Word. Examples from
Mermaid’s own documentation: a Venn diagram label printed over another,
and architecture diagram edges that run through a group’s label. Why:
Mermaid. Fix the diagram’s source, or report it to Mermaid.

## What was checked and what was not

Checked in Word for Mac: every converted figure opens, and exports to
PDF.

Not checked: Word for Windows, and clicking links inside Word.
