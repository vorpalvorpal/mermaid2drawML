# Text that sits where Mermaid put it (rules X1 to X4). Hand-built renders at
# page scale 1 unless a test says otherwise (a 200 px wide viewBox is drawn at
# natural size; `max_scale` shrinks it). 1 px = 9525 EMU = 15 twips at scale 1.
#
# Interface readings (the spec leaves them open):
#   - A scene item's `freeform` is a logical column of `scene$items`; the item
#     keeps its preset in `prst` (the emitter chooses custGeom from freeform).
#   - A bridge row's `spacing` is a field of the row (next to `bbox`, `runs`),
#     in px per gap; the scene's run table has the column `spacing` (a row
#     without it may have no such column or a column of 0).
#   - "No w:ind at all" and "w:ind with zero sides" are both read as "no
#     indent": paragraph_ind() reports 0 for a side that is not written.
#   - Row boxes are missing when the row has no `bbox` field.

# -- Figures ---------------------------------------------------------------------

# Each figure: the db shape, its drawn outline, its box, a label width that does
# not fit the preset's text rectangle but fits the whole box (tw_in), and one
# that fits the rectangle (tw_fit). Numbers, at slack 1.04:
#   ellipse   box 120 x 40, share 0.707, available 84.84; tw 100 needs 104
#             (84.84 < 104 <= 120); tw 70 needs 72.8 (fits)
#   diamond   box 120 x 40, share 0.5, available 60; tw 100 needs 104; tw 50
#             needs 52 (fits)
#   hexagon   box 115 x 50, adj 25000 (inset 12.5 / 50), share 0.761 * 0.98 =
#             0.7458, available 85.77; tw 95 needs 98.8 (<= 115); tw 80 needs
#             83.2 (fits)
#   roundRect box 120 x 40, rx 12 (adj 30000, r = 12), share 1 - 0.586 * 12 /
#             120 = 0.9414, available 112.97; tw 112 needs 116.48 (<= 120);
#             tw 100 needs 104 (fits)
#   parallelogram box 100 x 40, adj 25000 (inset 10 / 40), m = 250000, share
#             (1 - (1 + 5 * 0.1) / 6) * 0.98 = 0.735, available 73.5; tw 85
#             needs 88.4 (<= 100); tw 65 needs 67.6 (fits)
#   trapezoid box 100 x 40, adj 25000, m = 125000, share (1 - (2/3) * 0.2) *
#             0.98 = 0.8493, available 84.93; tw 90 needs 93.6 (<= 100); tw 80
#             needs 83.2 (fits)
xf_figs <- list(
  ellipse = list(db = "circle", prst = "ellipse", box = c(20, 20, 120, 40),
                 prim = function() prim_ellipse(80, 40, 60, 20), tw_in = 100, tw_fit = 70),
  diamond = list(db = "diamond", prst = "diamond", box = c(20, 20, 120, 40),
                 prim = function() prim_poly(list(c(80, 20), c(140, 40), c(80, 60), c(20, 40))),
                 tw_in = 100, tw_fit = 50),
  hexagon = list(db = "hexagon", prst = "hexagon", box = c(20, 20, 115, 50),
                 prim = function() {
                   prim_poly(list(c(32.5, 20), c(122.5, 20), c(135, 45), c(122.5, 70),
                                  c(32.5, 70), c(20, 45)))
                 }, tw_in = 95, tw_fit = 80),
  roundRect = list(db = "roundedRect", prst = "roundRect", box = c(20, 20, 120, 40),
                   prim = function() prim_rect(20, 20, 120, 40, rx = 12),
                   tw_in = 112, tw_fit = 100),
  parallelogram = list(db = "lean_right", prst = "parallelogram", box = c(20, 20, 100, 40),
                       prim = function() {
                         prim_poly(list(c(20, 60), c(110, 60), c(120, 20), c(30, 20)))
                       }, tw_in = 85, tw_fit = 65),
  trapezoid = list(db = "trapezoid", prst = "trapezoid", box = c(20, 20, 100, 40),
                   prim = function() {
                     prim_poly(list(c(20, 60), c(120, 60), c(110, 20), c(30, 20)))
                   }, tw_in = 90, tw_fit = 80)
)

# The node X of a figure with a one-row label `tw` px wide, centred unless
# `tx` (the label's left edge) is given.
xf_render <- function(fig, tw, tx = NULL, label = "Label") {
  spec <- xf_figs[[fig]]
  b <- spec$box
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  shape <- spec$prim()
  shape$anc <- anc
  tx <- tx %||% (b[1] + (b[3] - tw) / 2)
  txt <- prim_text(label, x = tx, y = b[2] + (b[4] - 16) / 2, w = tw, h = 16,
                   anc = anc_label(anc))
  mini_render(list(shape, txt), viewBox = c(0, 0, 2 * b[1] + b[3], 2 * b[2] + b[4]),
              db = mini_db(list(db_node("X", shape = spec$db, dom_id = dom, label = label))))
}

xf_doc <- function(...) dml_doc(build_diagram_xml(xf_render(...))$xml)

# The item holding the text of a one-node render (NULL rows when none).
xf_text_item <- function(render) {
  items <- build_scene(render)$items
  items[has_text(items), ]
}

# The preset's guides as the emitter must write them, per figure.
xf_expected <- list(
  ellipse = list(
    av = character(), gd = character(),
    ops = c("moveTo l,vc", "arcTo wd2 hd2 cd2 cd4", "arcTo wd2 hd2 3cd4 cd4",
            "arcTo wd2 hd2 0 cd4", "arcTo wd2 hd2 cd4 cd4", "close")),
  diamond = list(
    av = character(), gd = character(),
    ops = c("moveTo l,vc", "lnTo hc,t", "lnTo r,vc", "lnTo hc,b", "close")),
  hexagon = list(
    av = c(adj = "val 25000", vf = "val 115470"),
    gd = c(maxAdj = "*/ 50000 w ss", a = "pin 0 adj maxAdj", shd2 = "*/ hd2 vf 100000",
           x1 = "*/ ss a 100000", x2 = "+- r 0 x1", dy1 = "sin shd2 3600000",
           y1 = "+- vc 0 dy1", y2 = "+- vc dy1 0"),
    ops = c("moveTo l,vc", "lnTo x1,y1", "lnTo x2,y1", "lnTo r,vc", "lnTo x2,y2",
            "lnTo x1,y2", "close")),
  roundRect = list(
    av = NULL,     # adj: as written for the same figure when its label fits
    gd = c(a = "pin 0 adj 50000", x1 = "*/ ss a 100000", x2 = "+- r 0 x1", y2 = "+- b 0 x1"),
    ops = c("moveTo l,x1", "arcTo x1 x1 cd2 cd4", "lnTo x2,t", "arcTo x1 x1 3cd4 cd4",
            "lnTo r,y2", "arcTo x1 x1 0 cd4", "lnTo x1,b", "arcTo x1 x1 cd4 cd4", "close")),
  parallelogram = list(
    av = c(adj = "val 25000"),
    gd = c(maxAdj = "*/ 100000 w ss", a = "pin 0 adj maxAdj", x2 = "*/ ss a 100000",
           x5 = "+- r 0 x2"),
    ops = c("moveTo l,b", "lnTo x2,t", "lnTo r,t", "lnTo x5,b", "close")),
  trapezoid = list(
    av = c(adj = "val 25000"),
    gd = c(maxAdj = "*/ 50000 w ss", a = "pin 0 adj maxAdj", x2 = "*/ ss a 100000",
           x3 = "+- r 0 x2"),
    ops = c("moveTo l,b", "lnTo x2,t", "lnTo x3,t", "lnTo r,b", "close"))
)

# The adj a preset figure is written with when its label fits (NA: none).
xf_fit_adj <- function(fig) {
  s <- the_wsp(xf_doc(fig, xf_figs[[fig]]$tw_fit))
  unname(shape_adj(s)["adj"])
}

# -- X1. A figure whose label does not fit its text area is custom geometry --------

for (fig in names(xf_figs)) {
  local({
    fig <- fig
    spec <- xf_figs[[fig]]

    test_that(paste0("X1: a ", fig, " label that fits the box but not the text area is a freeform (scene)"), {
      it <- xf_text_item(xf_render(fig, spec$tw_in))
      expect_equal(nrow(it), 1L)
      expect_equal(it$kind, "shape")
      expect_equal(it$prst, spec$prst)
      expect_true("freeform" %in% names(it))
      expect_true(it[["freeform"]])
      expect_true(it$text[[1]]$wrap)
      expect_equal(it$text[[1]]$placement, "centre")
      expect_equal(it$text[[1]]$insets, c(0, 0, 0, 0))
      # no free text box beside it
      expect_equal(nrow(texts_of(build_scene(xf_render(fig, spec$tw_in))$items)), 0L)
    })

    test_that(paste0("X1: a ", fig, " freeform is written as custom geometry the preset's own"), {
      doc <- xf_doc(fig, spec$tw_in)
      s <- the_wsp(doc)
      expect_true(shape_is_custom(s))
      expect_true(is_missing_node(xfirst(s, "./wps:spPr/a:prstGeom")))
      g <- custgeom_parts(s)
      expect_true(g$present)
      want <- xf_expected[[fig]]
      expect_equal(g$ops, want$ops)
      expect_equal(g$gd, want$gd)
      if (is.null(want$av)) {
        adj <- xf_fit_adj(fig)
        want$av <- c(adj = paste("val", if (is.na(adj)) 16667 else adj))
      }
      expect_equal(g$av, want$av)
      expect_true(g$ah_empty)
      expect_true(g$cxn_empty)
      expect_equal(g$rect, list(l = "l", t = "t", r = "r", b = "b"))
      expect_equal(g$child_order, c("avLst", "gdLst", "ahLst", "cxnLst", "rect", "pathLst"))
      # one path, no w / h: the guides are in shape units
      expect_equal(g$n_paths, 1L)
      expect_length(g$path_attrs, 0L)
      expect_equal(utils::tail(g$ops, 1), "close")
      expect_length(schema_order_problems(doc), 0L)
    })

    test_that(paste0("X1: a ", fig, " freeform keeps its box, paint and wrapped text body"), {
      doc <- xf_doc(fig, spec$tw_in)
      fit <- the_wsp(xf_doc(fig, spec$tw_fit))
      s <- the_wsp(doc)
      expect_equal(unname(shape_ext(s)), unname(shape_ext(fit)))
      expect_equal(unname(shape_off(s)), unname(shape_off(fit)))
      expect_equal(shape_fill(s), shape_fill(fit))
      expect_equal(shape_ln(s), shape_ln(fit))
      expect_equal(shape_name(s), shape_name(fit))
      expect_equal(shape_paragraph_texts(s), "Label")
      bp <- body_pr(s)
      expect_equal(bp[["wrap"]], "square")
      expect_false(is_missing_node(xfirst(body_pr_node(s), "./a:noAutofit")))
      # insets are placed from the box itself: none for a centred label
      expect_equal(as.numeric(bp[c("lIns", "rIns")]), c(0, 0))
      expect_false(identical(xattr(xfirst(s, "./wps:cNvSpPr"), "txBox"), "1"))
    })

    test_that(paste0("X1: a ", fig, " label that fits its text area stays a preset"), {
      it <- xf_text_item(xf_render(fig, spec$tw_fit))
      expect_equal(nrow(it), 1L)
      expect_true("freeform" %in% names(it))
      expect_false(it[["freeform"]])
      expect_true(it$text[[1]]$wrap)
      s <- the_wsp(xf_doc(fig, spec$tw_fit))
      expect_false(shape_is_custom(s))
      expect_equal(shape_prst(s), spec$prst)
    })

    test_that(paste0("X1: a ", fig, " label wider than the box stays a free text box"), {
      # as wide as the box: 1.04 times too wide for it, and no tight case here
      tw <- spec$box[3]
      items <- build_scene(xf_render(fig, tw))$items
      expect_true("freeform" %in% names(items))
      expect_false(any(items[["freeform"]]))
      tx <- texts_of(items)
      expect_equal(nrow(tx), 1L)
      expect_equal(tx$text[[1]]$placement, "free")
      expect_false(tx$text[[1]]$wrap)
      doc <- xf_doc(fig, tw)
      expect_length(text_boxes(doc), 1L)
      expect_length(text_in_figures(doc), 0L)
      expect_equal(length(xfind(doc, "//a:custGeom")), 0L)
    })
  })
}

test_that("X1: an off-centre label in a narrow figure that fits the box is a freeform with an inset", {
  # ellipse box 20..140: 30 px wide at x = 30 leans left by 10 px; it needs
  # 31.2 <= 120 - 10 (inset measured from the box itself)
  r <- xf_render("ellipse", 30, tx = 30)
  it <- xf_text_item(r)
  expect_equal(nrow(it), 1L)
  expect_true(it[["freeform"]])
  expect_equal(it$text[[1]]$placement, "inset")
  expect_near(it$text[[1]]$insets, c(10, 0, 0, 0), tol = 0.01)
  s <- the_wsp(dml_doc(build_diagram_xml(r)$xml))
  expect_true(shape_is_custom(s))
  expect_equal(body_pr(s)[["wrap"]], "square")
  expect_near(as.numeric(body_pr(s)[["lIns"]]), 10 * 9525, tol = 3)
})

test_that("X1: a roundRect freeform has no corner offset in its insets", {
  # Box 200 x 40, rx = 20 (a pill, r = 20): the text rectangle is 1 - 0.586 *
  # 20 / 200 = 0.9414 of the width = 188.28, its edges 5.86 px inside the box.
  # A 186 px label 2 px from the left edge and 12 from the right (5 px off
  # centre): needs 186 * 1.04 = 193.44. As a preset the inset would be
  # reduced (2 - 5.86 < 0, so 0) and the rectangle holds 188.28 < 193.44: no
  # fit. The box less the plain inset is 200 - 2 = 198 >= 193.44: a freeform
  # with lIns = 2 px = 19050 EMU (the plain inset from the box).
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  shape <- prim_rect(20, 20, 200, 40, rx = 20)
  shape$anc <- anc
  txt <- prim_text("Label", x = 22, y = 32, w = 186, h = 16, anc = anc_label(anc))
  r <- mini_render(list(shape, txt), viewBox = c(0, 0, 240, 80),
                   db = mini_db(list(db_node("X", shape = "roundedRect", dom_id = dom))))
  it <- xf_text_item(r)
  expect_true(it[["freeform"]])
  expect_near(it$text[[1]]$insets, c(2, 0, 0, 0), tol = 0.01)
  s <- the_wsp(dml_doc(build_diagram_xml(r)$xml))
  expect_true(shape_is_custom(s))
  expect_near(as.numeric(body_pr(s)[["lIns"]]), 2 * 9525, tol = 3)
})

test_that("X1: a flipped figure keeps its flip as a freeform", {
  # lean_left is Word's parallelogram flipped horizontally (box 100 x 50, inset
  # 20 -> adj 40000, m = 200000, share 0.6533, available 65.3; tw 80 needs 83.2)
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  shape <- prim_poly(list(c(20, 20), c(100, 20), c(120, 70), c(40, 70)))
  shape$anc <- anc
  txt <- prim_text("Label", x = 30, y = 37, w = 80, h = 16, anc = anc_label(anc))
  r <- mini_render(list(shape, txt), viewBox = c(0, 0, 140, 90),
                   db = mini_db(list(db_node("X", shape = "lean_left", dom_id = dom))))
  it <- xf_text_item(r)
  expect_true(it[["freeform"]])
  expect_true(it$flip_h)
  s <- the_wsp(dml_doc(build_diagram_xml(r)$xml))
  expect_true(shape_is_custom(s))
  expect_true(shape_xfrm(s)$flipH)
  expect_false(shape_xfrm(s)$flipV)
  expect_near(unname(shape_ext(s)), c(100, 50) * 9525, tol = 2)
})

test_that("X1: a preset recognised from a simple path becomes a freeform too", {
  # ellipse prim, box 20..140 x 20..60, a 100 px label: as for the node
  doc_e <- generic_doc(list(prim_ellipse(80, 40, 60, 20),
                            prim_text("Label", x = 30, y = 32, w = 100, h = 16)))
  items <- generic_items(list(prim_ellipse(80, 40, 60, 20),
                              prim_text("Label", x = 30, y = 32, w = 100, h = 16)))
  it <- items[has_text(items), ]
  expect_equal(nrow(it), 1L)
  expect_equal(it$prst, "ellipse")
  expect_true(it[["freeform"]])
  expect_true(it$text[[1]]$wrap)
  s <- the_wsp(doc_e)
  expect_equal(custgeom_parts(s)$ops, xf_expected$ellipse$ops)

  # a roundRect from a rect prim with rx = 12 (120 x 40): available 112.97;
  # a 112 px label needs 116.48 <= 120
  rr <- list(prim_rect(20, 20, 120, 40, rx = 12),
             prim_text("Label", x = 24, y = 32, w = 112, h = 16))
  it <- generic_items(rr)
  it <- it[has_text(it), ]
  expect_equal(it$prst, "roundRect")
  expect_true(it[["freeform"]])
  s <- the_wsp(generic_doc(rr))
  expect_equal(custgeom_parts(s)$ops, xf_expected$roundRect$ops)

  # a polygon diamond stays custom geometry whose text area is its whole box:
  # merged, not marked freeform
  dia <- list(prim_poly(list(c(80, 20), c(140, 40), c(80, 60), c(20, 40))),
              prim_text("Label", x = 30, y = 32, w = 100, h = 16))
  it <- generic_items(dia)
  it <- it[has_text(it), ]
  expect_equal(it$kind, "shape")
  expect_true("freeform" %in% names(it))
  expect_false(it[["freeform"]])
})

test_that("X1: other presets and figures without a text rectangle are unchanged", {
  # rect 120 x 40: 100 fits (104 <= 120)
  rect <- function(tw) {
    generic_items(list(prim_rect(20, 20, 120, 40),
                       prim_text("Label", x = 20 + (120 - tw) / 2, y = 32, w = tw, h = 16)))
  }
  it <- rect(100)
  expect_true("freeform" %in% names(it))
  expect_false(it[["freeform"]])
  # 124.8 needs more than 120 but is within 10 %: tight, merged, not a freeform
  it <- rect(120)
  expect_equal(nrow(it), 1L)
  expect_false(it[["freeform"]])
  expect_false(it$text[[1]]$wrap)
  # 138 is over the tight limit: a free text box, the shape not a freeform
  it <- rect(138)
  expect_true("freeform" %in% names(it))
  expect_false(any(it[["freeform"]]))
  expect_equal(texts_of(it)$text[[1]]$placement, "free")
  doc <- generic_doc(list(prim_rect(20, 20, 120, 40),
                          prim_text("Label", x = 11, y = 32, w = 138, h = 16)))
  expect_length(xfind(doc, "//a:custGeom"), 0L)
  # cloud has no text rectangle: its label stays free, whatever its size
  cloud <- prim_path("M20,20 L140,20 L140,60 L20,60 Z")
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  cloud$anc <- anc
  r <- mini_render(list(cloud, prim_text("Label", x = 70, y = 32, w = 20, h = 16,
                                         anc = anc_label(anc))),
                   viewBox = c(0, 0, 160, 80),
                   db = mini_db(list(db_node("X", shape = "cloud", dom_id = dom))))
  items <- build_scene(r)$items
  expect_true("freeform" %in% names(items))
  expect_false(any(items[["freeform"]]))
  expect_equal(texts_of(items)$text[[1]]$placement, "free")
})

test_that("X1: freeform is a logical column of every scene, FALSE unless a figure was merged this way", {
  items <- fixture_scene("flowchart-full")$items
  expect_true("freeform" %in% names(items))
  expect_type(items[["freeform"]], "logical")
  expect_false(anyNA(items[["freeform"]]))
  # groups, lines and texts are never freeform
  expect_false(any(items[["freeform"]][items$kind != "shape"]))
  items <- generic_items(list(prim_rect(20, 20, 100, 40), prim_text("Hi", x = 50, y = 32, w = 40, h = 16)))
  expect_true("freeform" %in% names(items))
  expect_false(any(items[["freeform"]]))
})

test_that("X1: a freeform without an adjust gets the preset's default guide values", {
  # emit alone: the fitting render's item, marked freeform, its adjust removed
  defaults <- list(roundRect = c(adj = "val 16667"),
                   hexagon = c(adj = "val 25000", vf = "val 115470"),
                   parallelogram = c(adj = "val 25000"),
                   trapezoid = c(adj = "val 25000"),
                   ellipse = character(), diamond = character())
  for (fig in names(defaults)) {
    sc <- build_scene(xf_render(fig, xf_figs[[fig]]$tw_fit))
    i <- which(has_text(sc$items))
    expect_length(i, 1L)
    if (!"freeform" %in% names(sc$items)) sc$items$freeform <- FALSE
    sc$items$freeform[[i]] <- TRUE
    sc$items$adj[[i]] <- numeric(0)
    s <- the_wsp(dml_doc(build_diagram_xml(sc)$xml))
    expect_true(shape_is_custom(s), info = fig)
    expect_equal(custgeom_parts(s)$av, defaults[[fig]], info = fig)
  }
})

test_that("X1: the path element counts", {
  counts <- list(ellipse = c(arcTo = 4, lnTo = 0), diamond = c(arcTo = 0, lnTo = 3),
                 hexagon = c(arcTo = 0, lnTo = 5), roundRect = c(arcTo = 4, lnTo = 3),
                 parallelogram = c(arcTo = 0, lnTo = 3), trapezoid = c(arcTo = 0, lnTo = 3))
  for (fig in names(counts)) {
    s <- the_wsp(xf_doc(fig, xf_figs[[fig]]$tw_in))
    g <- custgeom_parts(s)
    ops <- as.character(g$ops)
    expect_equal(c(arcTo = sum(startsWith(ops, "arcTo")), lnTo = sum(startsWith(ops, "lnTo"))),
                 counts[[fig]], info = fig)
    expect_equal(sum(startsWith(ops, "moveTo")), 1L, info = fig)
  }
})

# -- X2. Rows are indented to where the browser drew them -------------------------

# A two-row text whose rows are `widths` px wide and centred at `centres`;
# `anchor` as for prim_text (the rows' edges are as given).
xf_rows <- function(centres, widths, y = 30, h = 40, anchor = "middle", texts = c("one", "two")) {
  x <- centres - widths / 2
  p <- prim_text(texts, x = min(x), y = y, w = max(x + widths) - min(x), h = h, anchor = anchor)
  for (i in seq_along(centres)) {
    p$rows[[i]]$bbox[[1]] <- x[[i]]
    p$rows[[i]]$bbox[[3]] <- widths[[i]]
  }
  p
}

# The rect 20..180 x 20..80 (body centre 100, width 160) holding `text`.
xf_in_rect <- function(text, ..., viewBox = c(0, 0, 200, 100), rect = c(20, 20, 160, 60)) {
  quietly_expected(
    generic_doc(list(prim_rect(rect[1], rect[2], rect[3], rect[4]), text), viewBox = viewBox, ...)
  )
}

xf_inds <- function(doc) unname(doc_indents(doc))

# Where the one text of a drawing is: "wrapped", "tight", "free" or "other".
text_state_of <- function(doc) {
  merged <- text_in_figures(doc)
  free <- text_boxes(doc)
  if (length(merged) == 1L && length(free) == 0L) {
    return(switch(body_pr(merged[[1]])[["wrap"]], square = "wrapped", none = "tight", "other"))
  }
  if (length(merged) == 0L && length(free) == 1L) return("free")
  "other"
}

test_that("X2: a wrapped body is indented on one side by twice the row's offset from its centre", {
  # rows 80 wide centred at 88 and 112 in a body centred at 100:
  # d = 2 * (88 - 100) = -24 -> w:right 24 * 15 = 360; d = +24 -> w:left 360
  p <- xf_rows(c(88, 112), c(80, 80))
  doc <- xf_in_rect(p)
  expect_equal(text_state_of(doc), "wrapped")
  expect_equal(xf_inds(doc), rbind(c(0, 360), c(360, 0)))
})

test_that("X2: the indent follows the page scale and font_scale", {
  p <- xf_rows(c(88, 112), c(80, 80))
  # 24 px * 15 * 0.5 = 180; * 1.25 = 450; both = 225
  expect_equal(xf_inds(xf_in_rect(p, max_scale = 0.5)), rbind(c(0, 180), c(180, 0)))
  expect_equal(xf_inds(xf_in_rect(p, font_scale = 1.25)), rbind(c(0, 450), c(450, 0)))
  expect_equal(xf_inds(xf_in_rect(p, max_scale = 0.5, font_scale = 1.25)),
               rbind(c(0, 225), c(225, 0)))
})

test_that("X2: the indent goes in w:pPr after w:spacing and before w:jc", {
  doc <- xf_in_rect(xf_rows(c(88, 112), c(80, 80)))
  for (p in as.list(xfind(doc, "//w:txbxContent/w:p"))) {
    kids <- paragraph_ppr_names(p)
    expect_true(all(c("spacing", "ind", "jc") %in% kids))
    expect_lt(match("spacing", kids), match("ind", kids))
    expect_lt(match("ind", kids), match("jc", kids))
  }
  expect_length(schema_order_problems(doc), 0L)
})

test_that("X2: an indent under 10 twips is not written; the sum on a side is what counts", {
  # offsets 0.3 px: d = 0.6 -> 9 twips: nothing. offsets 0.4: d = 0.8 -> 12
  expect_equal(xf_inds(xf_in_rect(xf_rows(c(99.7, 100.3), c(80, 80)))), rbind(c(0, 0), c(0, 0)))
  expect_equal(xf_inds(xf_in_rect(xf_rows(c(99.6, 100.4), c(80, 80)))), rbind(c(0, 12), c(12, 0)))
  # at page scale 0.5 the 24 px offsets are 180; 0.8 px is 6 twips: nothing
  expect_equal(xf_inds(xf_in_rect(xf_rows(c(99.6, 100.4), c(80, 80)), max_scale = 0.5)),
               rbind(c(0, 0), c(0, 0)))
})

test_that("X2: a one-row text centred in its body has no indent", {
  p <- prim_text("alone", x = 60, y = 40, w = 80, h = 20)
  expect_equal(xf_inds(xf_in_rect(p)), rbind(c(0, 0)))
})

test_that("X2: left- and right-aligned texts have no indents", {
  # rows start at x = 30 (left) or end at 150 (right) whatever their widths
  left <- xf_rows(c(70, 60), c(80, 60), anchor = "start")
  expect_equal(xf_inds(xf_in_rect(left)), rbind(c(0, 0), c(0, 0)))
  right <- xf_rows(c(110, 120), c(80, 60), anchor = "end")
  expect_equal(xf_inds(xf_in_rect(right)), rbind(c(0, 0), c(0, 0)))
})

test_that("X2: a text without row boxes has no indents", {
  p <- xf_rows(c(88, 112), c(80, 80))
  for (i in 1:2) p$rows[[i]]$bbox <- NULL
  expect_equal(xf_inds(xf_in_rect(p)), rbind(c(0, 0), c(0, 0)))
})

test_that("X2: a tight text is indented on both sides, less 7.5 twips Word pads each side with", {
  # rect 20..220 (body centre 120, width 200); rows 187 wide at 21.5..208.5
  # and 31.5..218.5 (centres 115 and 125, d = -10 and +10)
  # row 1: left (21.5 - 20) * 15 - 7.5 = 15; right (220 - 208.5) * 15 - 7.5 = 165
  # row 2: left (31.5 - 20) * 15 - 7.5 = 165; right (220 - 218.5) * 15 - 7.5 = 15
  # fits alone (187 * 1.04 = 194.5 <= 200) but not with |d| (197 * 1.04 = 204.9)
  p <- xf_rows(c(115, 125), c(187, 187))
  doc <- xf_in_rect(p, viewBox = c(0, 0, 240, 100), rect = c(20, 20, 200, 60))
  expect_equal(text_state_of(doc), "tight")
  expect_equal(xf_inds(doc), rbind(c(15, 165), c(165, 15)))
  expect_length(schema_order_problems(doc), 0L)
  # the same rows centred on the body (d = 0) fit and are wrapped, no indents
  doc0 <- xf_in_rect(xf_rows(c(120, 120), c(187, 187)), viewBox = c(0, 0, 240, 100),
                     rect = c(20, 20, 200, 60))
  expect_equal(text_state_of(doc0), "wrapped")
  expect_equal(xf_inds(doc0), rbind(c(0, 0), c(0, 0)))
})

test_that("X2: a tight text's indents follow the page scale", {
  # rows 192 wide: 23..215 and 25..217; centres 119 and 121 (|d| = 2):
  # (192 + 2) * 1.04 = 201.8 > 200 so not wrapped; 192 <= 220 so tight
  # scale 0.5: row 1 left 3 * 7.5 - 7.5 = 15, right (220 - 215) * 7.5 - 7.5 = 30;
  #            row 2 left 5 * 7.5 - 7.5 = 30, right 3 * 7.5 - 7.5 = 15
  p <- xf_rows(c(119, 121), c(192, 192))
  doc <- xf_in_rect(p, viewBox = c(0, 0, 240, 100), rect = c(20, 20, 200, 60), max_scale = 0.5)
  expect_equal(text_state_of(doc), "tight")
  expect_equal(xf_inds(doc), rbind(c(15, 30), c(30, 15)))
})

test_that("X2: the fit test counts |d|: a label that fits an ellipse alone becomes a freeform with it", {
  # ellipse box 20..140, available 84.85; rows 80 wide: 83.2 fits when centred
  mk <- function(centres) {
    p <- xf_rows(centres, c(80, 80), y = 24, h = 32)
    dom <- "flowchart-X-0"
    anc <- anc_node(dom, id = "X")
    shape <- prim_ellipse(80, 40, 60, 20)
    shape$anc <- anc
    p$anc <- anc_label(anc)
    mini_render(list(shape, p), viewBox = c(0, 0, 160, 80),
                db = mini_db(list(db_node("X", shape = "circle", dom_id = dom))))
  }
  it <- xf_text_item(mk(c(80, 80)))
  expect_false(it[["freeform"]])
  # rows centred at 78 and 82: d = -4 and +4; (80 + 4) * 1.04 = 87.4 > 84.85
  r <- mk(c(78, 82))
  it <- xf_text_item(r)
  expect_equal(nrow(it), 1L)
  expect_true(it[["freeform"]])
  # and the indent is written inside the freeform: 4 px * 15 = 60 twips
  doc <- dml_doc(build_diagram_xml(r)$xml)
  expect_true(shape_is_custom(the_wsp(doc)))
  expect_equal(xf_inds(doc), rbind(c(0, 60), c(60, 0)))
})

test_that("X2: a merged text is indented from the shape's box less its insets", {
  # a centred text has zero insets, so the body is the whole box (20..180)
  p <- xf_rows(c(88, 112), c(80, 80))
  items <- generic_items(list(prim_rect(20, 20, 160, 60), p))
  expect_equal(items$text[[1]]$align, "center")
  expect_equal(items$text[[1]]$insets, c(0, 0, 0, 0))
})

# -- X3. Centred and right-aligned free text boxes keep their place ---------------

# A free text of w = 50 at x = 30, y = 40 (box centre 55, 50), h = 20.
xf_free <- function(anchor = "middle", rot = 0, ..., text = NULL, x = 30, w = 50,
                    viewBox = c(0, 0, 200, 100)) {
  p <- text %||% prim_text("Free", x = x, y = 40, w = w, h = 20, anchor = anchor, rot = rot)
  quietly_expected(generic_doc(list(p), viewBox = viewBox, ...))
}

# The written box of a free text, root EMU.
xf_box <- function(doc) abs_box(the_wsp(doc))

# The width written for a free text w px wide: w * slack * 1.25 + 4.
xf_written_w <- function(w, slack) w * slack * 1.25 + 4

test_that("X3: a centred free text is written wider, about the same centre, wrapped", {
  # 50 * 1.04 * 1.25 + 4 = 69
  left <- xf_box(xf_free("start"))
  doc <- xf_free("middle")
  s <- the_wsp(doc)
  b <- abs_box(s)
  expect_near(b[["w"]], 69 * 9525, tol = 2)
  expect_near(b[["x"]] + b[["w"]] / 2, left[["x"]] + left[["w"]] / 2, tol = 2)
  expect_equal(unname(b[["y"]]), unname(left[["y"]]))
  expect_equal(unname(b[["h"]]), unname(left[["h"]]))
  expect_equal(body_pr(s)[["wrap"]], "square")
  expect_false(is_missing_node(xfirst(body_pr_node(s), "./a:noAutofit")))
  expect_equal(xattr(xfirst(s, "./wps:cNvSpPr"), "txBox"), "1")
  expect_equal(shape_fill(s)$kind, "none")
  expect_equal(shape_ln(s)$kind, "none")
  expect_length(schema_order_problems(doc), 0L)
})

test_that("X3: a right-aligned free text keeps its right edge", {
  left <- xf_box(xf_free("start"))
  s <- the_wsp(xf_free("end"))
  b <- abs_box(s)
  expect_near(b[["w"]], 69 * 9525, tol = 2)
  expect_near(b[["x"]] + b[["w"]], left[["x"]] + left[["w"]], tol = 2)
  expect_equal(body_pr(s)[["wrap"]], "square")
  expect_equal(xattr(xfirst(s, "./wps:cNvSpPr"), "txBox"), "1")
})

test_that("X3: a left-aligned free text is written as before", {
  s <- the_wsp(xf_free("start"))
  b <- abs_box(s)
  expect_near(b[["w"]], 50 * 9525, tol = 2)
  expect_equal(body_pr(s)[["wrap"]], "none")
  expect_equal(xattr(xfirst(s, "./wps:cNvSpPr"), "txBox"), "1")
})

test_that("X3: the width uses the text slack: font override and font_scale", {
  # w = 50. Segoe UI: 1.15; font_scale 1.5: 1.04 * 1.5 = 1.56; both: 1.15 * 1.5
  cases <- list(
    list(args = list(word_font_family = "Segoe UI"), slack = 1.15),
    list(args = list(font_scale = 1.5), slack = 1.56),
    list(args = list(word_font_family = "Segoe UI", font_scale = 1.5), slack = 1.725)
  )
  for (cs in cases) {
    left <- xf_box(rlang::exec(xf_free, "start", !!!cs$args))
    for (anchor in c("middle", "end")) {
      b <- xf_box(rlang::exec(xf_free, anchor, !!!cs$args))
      info <- paste(anchor, cs$slack)
      expect_near(b[["w"]], xf_written_w(50, cs$slack) * 9525, tol = 2, info = info)
      if (anchor == "middle") {
        expect_near(b[["x"]] + b[["w"]] / 2, left[["x"]] + left[["w"]] / 2, tol = 2, info = info)
      } else {
        expect_near(b[["x"]] + b[["w"]], left[["x"]] + left[["w"]], tol = 2, info = info)
      }
    }
  }
})

test_that("X3: the written box follows the page scale", {
  b <- xf_box(xf_free("middle", max_scale = 0.5))
  expect_near(b[["w"]], 69 * 9525 * 0.5, tol = 2)
})

test_that("X3: a rotated right-aligned text keeps its right edge: the centre moves against the reading direction", {
  # w = 50 -> W = 69; the centre moves (69 - 50) / 2 = 9.5 px back along the
  # text's own direction (cos a, sin a) clockwise from +x
  for (rot in c(90, 30)) {
    twin <- xf_box(xf_free("start", rot = rot))
    s <- the_wsp(xf_free("end", rot = rot))
    b <- abs_box(s)
    a <- rot * pi / 180
    centre <- c(b[["x"]] + b[["w"]] / 2, b[["y"]] + b[["h"]] / 2)
    twin_centre <- c(twin[["x"]] + twin[["w"]] / 2, twin[["y"]] + twin[["h"]] / 2)
    expect_near(centre, twin_centre - 9.5 * 9525 * c(cos(a), sin(a)), tol = 3,
                info = paste("rot", rot))
    expect_near(b[["w"]], 69 * 9525, tol = 2, info = paste("rot", rot))
    expect_equal(shape_xfrm(s)$rot, rot * 60000, info = paste("rot", rot))
  }
})

test_that("X3: a rotated centred text keeps its centre", {
  twin <- xf_box(xf_free("start", rot = 90))
  b <- xf_box(xf_free("middle", rot = 90))
  expect_near(c(b[["x"]] + b[["w"]] / 2, b[["y"]] + b[["h"]] / 2),
              c(twin[["x"]] + twin[["w"]] / 2, twin[["y"]] + twin[["h"]] / 2), tol = 2)
  expect_near(b[["w"]], 69 * 9525, tol = 2)
})

test_that("X3: the group boxes and the drawing's size are those of Mermaid's boxes", {
  # a label near the right edge: 140..200 centred at 170 is written 82 wide
  # (60 * 1.04 * 1.25 + 4), 129..211, beyond the 200 px viewBox
  left <- xf_free("start", x = 140, w = 60)
  for (anchor in c("middle", "end")) {
    doc <- xf_free(anchor, x = 140, w = 60)
    expect_equal(root_ext(doc), root_ext(left), info = anchor)
    expect_equal(inline_extent(doc), inline_extent(left), info = anchor)
  }
  # scene items are Mermaid's boxes: the item is 60 wide
  it <- texts_of(generic_items(list(prim_text("Free", x = 140, y = 40, w = 60, h = 20))))
  expect_equal(it$w, 60)

  # a figure's group is the figure's box whatever the free text written inside it
  r <- xf_render("ellipse", 120)      # as wide as the box: stays free, written 158 wide
  doc <- dml_doc(build_diagram_xml(r)$xml)
  g <- shape_named(doc, node_name("X"))
  expect_true(is_group_node(g))
  expect_near(unname(shape_ext(g)), c(120, 40) * 9525, tol = 2)
  tb <- text_boxes(doc)[[1]]
  expect_near(abs_box(tb)[["w"]], xf_written_w(120, 1.04) * 9525, tol = 2)
  items <- build_scene(r)$items
  expect_equal(unname(unlist(items[items$kind == "group", c("w", "h")][1, ])), c(120, 40))
})

test_that("X3: X2's indents apply inside the written box, about the text's own box", {
  # text box 30..130 (centre 80); rows 90 wide at centres 75 and 85:
  # d = -10 and +10 -> 150 twips; the written box shares the centre 80
  p <- xf_rows(c(75, 85), c(90, 90), y = 40, h = 40)
  doc <- xf_free(text = p)
  s <- the_wsp(doc)
  expect_equal(body_pr(s)[["wrap"]], "square")
  expect_near(abs_box(s)[["w"]], xf_written_w(100, 1.04) * 9525, tol = 2)
  expect_equal(xf_inds(doc), rbind(c(0, 150), c(150, 0)))
  # left-aligned (a different text box x here): no indents, no widening
  expect_equal(xf_inds(xf_free(text = xf_rows(c(75, 85), c(90, 90), y = 40, h = 40, anchor = "start"))),
               rbind(c(0, 0), c(0, 0)))
  expect_equal(xf_inds(xf_free(text = xf_rows(c(75, 85), c(90, 90), y = 40, h = 40, anchor = "end"))),
               rbind(c(0, 0), c(0, 0)))
})

# -- X4. Squeezed text (SVG textLength) ---------------------------------------------

# A free (or merged) one-row text whose runs share the row's spacing `s` (px).
xf_squeezed <- function(spacing, texts = list("<<per", "son>>"), anchor = "middle",
                        x = 60, w = 80) {
  p <- prim_text(rows = list(purrr::map(texts, text_run)), x = x, y = 40, w = w, h = 20,
                 anchor = anchor)
  if (!is.null(spacing)) p$rows[[1]]$spacing <- spacing
  p
}

sp_col <- function(tbl) if (is.null(tbl[["spacing"]])) rep(0, nrow(tbl)) else tbl[["spacing"]]

test_that("X4: a row's bridge spacing goes on all its runs in the scene", {
  items <- generic_items(list(xf_squeezed(-0.4)))
  tbl <- items$text[[1]]$rows[[1]]
  expect_equal(nrow(tbl), 2L)
  expect_true("spacing" %in% names(tbl))
  expect_type(tbl[["spacing"]], "double")
  expect_equal(tbl[["spacing"]], c(-0.4, -0.4))
})

test_that("X4: rows without spacing have 0 (or no column)", {
  items <- generic_items(list(xf_squeezed(NULL)))
  expect_equal(sp_col(items$text[[1]]$rows[[1]]), c(0, 0))
  p <- prim_text(c("a", "b"), x = 20, y = 20, w = 40, h = 40)
  p$rows[[2]]$spacing <- 0.25
  tbls <- generic_items(list(p))$text[[1]]$rows
  expect_equal(sp_col(tbls[[1]]), 0)
  expect_equal(sp_col(tbls[[2]]), 0.25)
})

test_that("X4: spacing is merged with the text into a shape", {
  items <- generic_items(list(prim_rect(20, 20, 160, 60), xf_squeezed(-0.4)))
  expect_equal(nrow(items), 1L)
  expect_equal(items$text[[1]]$rows[[1]][["spacing"]], c(-0.4, -0.4))
})

spacing_vals <- function(doc) {
  purrr::map_dbl(as.list(xfind(doc, "//w:r[w:t]")), run_char_spacing)
}

test_that("X4: a run's spacing is written as w:spacing in twips, rounded", {
  # 15 twips per px: -1.2 -> -18; 0.35 -> 5.25 -> 5; -0.37 -> -5.55 -> -6; 0.8 -> 12
  for (cs in list(c(-1.2, -18), c(0.35, 5), c(-0.37, -6), c(0.8, 12))) {
    doc <- xf_free(text = xf_squeezed(cs[[1]]))
    expect_equal(spacing_vals(doc), c(cs[[2]], cs[[2]]), info = as.character(cs[[1]]))
  }
})

test_that("X4: a spacing that rounds to zero, or none, writes no w:spacing", {
  # 0.02 px * 15 = 0.3 twips -> 0
  expect_equal(spacing_vals(xf_free(text = xf_squeezed(0.02))), c(NA_real_, NA_real_))
  expect_equal(spacing_vals(xf_free(text = xf_squeezed(0))), c(NA_real_, NA_real_))
  expect_equal(spacing_vals(xf_free(text = xf_squeezed(NULL))), c(NA_real_, NA_real_))
})

test_that("X4: the twips follow the page scale and font_scale", {
  # -1.2 px: 0.5 -> -9; font_scale 1.5 -> -27
  p <- xf_squeezed(-1.2)
  expect_equal(spacing_vals(xf_free(text = p, max_scale = 0.5)), c(-9, -9))
  expect_equal(spacing_vals(xf_free(text = p, font_scale = 1.5)), c(-27, -27))
})

test_that("X4: w:spacing comes after w:color and before w:kern and w:sz in the run's properties", {
  doc <- xf_free(text = xf_squeezed(-1.2))
  for (r in as.list(xfind(doc, "//w:r[w:t]"))) {
    kids <- run_rpr_names(r)
    expect_true("spacing" %in% kids)
    expect_lt(match("spacing", kids), match("kern", kids))
    expect_lt(match("kern", kids), match("sz", kids))
    if ("color" %in% kids) expect_lt(match("color", kids), match("spacing", kids))
  }
  expect_length(schema_order_problems(doc), 0L)
})

# A centred one-row text in the rect 20..180 (body centre 100): free of X2's
# indents unless the row is off centre.
xf_sq_in_rect <- function(spacing, ..., anchor = "middle") {
  xf_in_rect(xf_squeezed(spacing, x = 60, w = 80, anchor = anchor), ...)
}

test_that("X4: a squeezed row adds its |spacing| to the right indent", {
  # -1.0 px -> -15 twips: right 15 (>= 10), left 0
  doc <- xf_sq_in_rect(-1)
  expect_equal(spacing_vals(doc), c(-15, -15))
  expect_equal(xf_inds(doc), rbind(c(0, 15)))
  # under 10 twips on its own: not written (-0.4 px -> -6)
  expect_equal(xf_inds(xf_sq_in_rect(-0.4)), rbind(c(0, 0)))
})

test_that("X4: a widened centred row adds its spacing to the left indent", {
  doc <- xf_sq_in_rect(1)
  expect_equal(spacing_vals(doc), c(15, 15))
  expect_equal(xf_inds(doc), rbind(c(15, 0)))
  # a left-aligned row (60 px wide, 10 px from the left edge of the rect,
  # 90 from the right) is not shifted
  doc <- xf_in_rect(xf_squeezed(1, x = 30, w = 60, anchor = "start"))
  expect_equal(spacing_vals(doc), c(15, 15))
  expect_equal(xf_inds(doc)[, 1], 0)
})

test_that("X4: the corrections add to X2's indents", {
  # rows 80 wide at centres 88 and 112: d = -24 and +24 -> 360 twips;
  # row 1 squeezed by -1 px (-15): right 375; row 2 widened by +1 (15): left 375
  p <- xf_rows(c(88, 112), c(80, 80))
  p$rows[[1]]$spacing <- -1
  p$rows[[2]]$spacing <- 1
  expect_equal(xf_inds(xf_in_rect(p)), rbind(c(0, 375), c(375, 0)))
})

test_that("X4: the 10-twip threshold applies to the sum on each side", {
  # d = -0.6 -> right 9 and spacing -15: right 24; d = +0.6 -> left 9, +15: 24
  p <- xf_rows(c(99.7, 100.3), c(80, 80))
  p$rows[[1]]$spacing <- -1
  p$rows[[2]]$spacing <- 1
  expect_equal(xf_inds(xf_in_rect(p)), rbind(c(0, 24), c(24, 0)))
})
