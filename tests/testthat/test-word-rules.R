# What real Word needs (rules W1 to W7; W8 is in test-word.R). Each rule was
# found by opening the package's output in Word. Hand-built renders at page
# scale 1 unless a test says otherwise (a 200 px wide viewBox is drawn at
# natural size; `max_scale` shrinks it).

# -- W1. A preset's adjust list names all its guides -------------------------------

hexagon_prim <- function(x = 20, y = 20, w = 100, h = 40, inset = 10) {
  prim_poly(list(c(x + inset, y), c(x + w - inset, y), c(x + w, y + h / 2),
                 c(x + w - inset, y + h), c(x + inset, y + h), c(x, y + h / 2)))
}

guides_of <- function(doc, prst) {
  gds <- xfind(doc, sprintf("//a:prstGeom[@prst='%s']/a:avLst/a:gd", prst))
  stats::setNames(as.numeric(sub("^val\\s+", "", xattr(gds, "fmla"))), xattr(gds, "name"))
}

test_that("W1: a hexagon with an adjust names both guides, adj and vf", {
  doc <- dml_doc(build_diagram_xml(one_node_render("hexagon", hexagon_prim()))$xml)
  g <- guides_of(doc, "hexagon")
  expect_setequal(names(g), c("adj", "vf"))
  expect_equal(g[["vf"]], 115470)
  expect_equal(g[["adj"]], 25000)
})

test_that("W1: the hexagon of flowchart-full has both guides", {
  g <- guides_of(fixture_doc("flowchart-full"), "hexagon")
  expect_setequal(names(g), c("adj", "vf"))
  expect_equal(g[["vf"]], 115470)
})

for_each_fixture("W1: no hexagon has adj without vf", function(name) {
  doc <- fixture_doc(name)
  bad <- purrr::keep(as.list(xfind(doc, "//a:prstGeom[@prst='hexagon']/a:avLst")), function(av) {
    gd <- xattr(xfind(av, "./a:gd"), "name")
    "adj" %in% gd && !"vf" %in% gd
  })
  expect_length(bad, 0L)
})

for_each_fixture("W1: roundRect, parallelogram and trapezoid have only the guide adj", function(name) {
  doc <- fixture_doc(name)
  bad <- purrr::map_chr(c("roundRect", "parallelogram", "trapezoid"), function(prst) {
    avs <- as.list(xfind(doc, sprintf("//a:prstGeom[@prst='%s']/a:avLst", prst)))
    ok <- purrr::map_lgl(avs, function(av) {
      gd <- xattr(xfind(av, "./a:gd"), "name")
      length(gd) == 0L || identical(gd, "adj")
    })
    if (all(ok)) "" else prst
  })
  expect_equal(bad[bad != ""], character())
})

# -- W2. Text in a shape: wrapped, free, or tight ---------------------------------

# A single node of a figure, its box and the share of the box's width that is
# Word's text rectangle (the spec's table; NA: the rectangle is off centre).
# roundRect's share depends on its adjust and is read from the output.
fig_spec <- function(fig) {
  switch(fig,
    rect = list(shape = "squareRect", prim = prim_rect(20, 20, 120, 40),
                box = c(20, 20, 120, 40), share = 1),
    roundRect = list(shape = "roundedRect", prim = prim_rect(20, 20, 120, 40, rx = 8),
                     box = c(20, 20, 120, 40), share = NA_real_),
    ellipse = list(shape = "circle", prim = prim_ellipse(80, 40, 60, 20),
                   box = c(20, 20, 120, 40), share = 0.707),
    diamond = list(shape = "diamond",
                   prim = prim_poly(list(c(80, 20), c(140, 40), c(80, 60), c(20, 40))),
                   box = c(20, 20, 120, 40), share = 0.5),
    # w / h = 2.3, adj 25000: the formula gives 0.761, times 0.98 (A1)
    hexagon = list(shape = "hexagon", prim = hexagon_prim(20, 20, 115, 50, inset = 12.5),
                   box = c(20, 20, 115, 50), share = 0.761 * 0.98),
    cloud = list(shape = "cloud", prim = prim_path("M20,20 L140,20 L140,60 L20,60 Z"),
                 box = c(20, 20, 120, 40), share = NA_real_),
    stop("unknown figure ", fig)
  )
}

# The node X of figure `spec` with a label `tw` px wide, centred unless `tx`
# (the label's left edge) is given.
fig_render <- function(spec, tw, tx = NULL, label = "Label") {
  b <- spec$box
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  shape <- spec$prim
  shape$anc <- anc
  tx <- tx %||% (b[1] + (b[3] - tw) / 2)
  txt <- prim_text(label, x = tx, y = b[2] + (b[4] - 16) / 2, w = tw, h = 16,
                   anc = anc_label(anc))
  mini_render(list(shape, txt), viewBox = c(0, 0, 2 * b[1] + b[3], 2 * b[2] + b[4]),
              db = mini_db(list(db_node("X", shape = spec$shape, dom_id = dom, label = label))))
}

fig_xml <- function(spec, tw, tx = NULL, ...) {
  dml_doc(build_diagram_xml(fig_render(spec, tw, tx), ...)$xml)
}

# The share of a figure's width that is its text rectangle (roundRect: from
# the adjust it is written with).
fig_share <- function(fig) {
  spec <- fig_spec(fig)
  if (!is.na(spec$share) || fig == "cloud") return(spec$share)
  doc <- fig_xml(spec, 10)
  adj <- xattr(xfirst(doc, "//a:prstGeom[@prst='roundRect']/a:avLst/a:gd[@name='adj']"), "fmla")
  adj <- if (is.na(adj)) 16667 else as.numeric(sub("^val\\s+", "", adj))
  r <- adj / 1e5 * min(spec$box[3], spec$box[4])
  1 - 0.586 * r / spec$box[3]
}

# Where the text of a one-node diagram ended up: "wrapped", "tight", "free"
# (a text box of its own, the figure holding no text) or "other".
text_state <- function(doc) {
  merged <- text_in_figures(doc)
  free <- text_boxes(doc)
  if (length(merged) == 1L && length(free) == 0L) {
    wrap <- body_pr(merged[[1]])[["wrap"]]
    return(switch(wrap, square = "wrapped", none = "tight", "other"))
  }
  if (length(merged) == 0L && length(free) == 1L) return("free")
  "other"
}

fit_figures <- c("rect", "roundRect", "ellipse", "diamond", "hexagon")

for (fig in fit_figures) {
  test_that(paste0("W2: text that fits the text rectangle with a margin is wrapped in ", fig), {
    spec <- fig_spec(fig)
    avail <- fig_share(fig) * spec$box[3]
    doc <- fig_xml(spec, 0.85 * avail)
    expect_equal(text_state(doc), "wrapped")
    s <- the_wsp(doc)
    expect_equal(shape_paragraph_texts(s), "Label")
    bp <- body_pr(s)
    expect_equal(bp[["wrap"]], "square")
    expect_false(is_missing_node(xfirst(body_pr_node(s), "./a:noAutofit")))
    expect_true(is_missing_node(xfirst(body_pr_node(s), "./a:normAutofit")))
    # the shape keeps its size
    expect_near(unname(shape_ext(s)), spec$box[3:4] * 9525, tol = 2)
    # the scene says so
    items <- build_scene(fig_render(spec, 0.85 * avail))$items
    it <- items[has_text(items), ]
    expect_equal(nrow(it), 1L)
    expect_equal(it$kind, "shape")
    expect_true(it$text[[1]]$wrap)
  })

  test_that(paste0("W2: text too wide for the whole box is a free text box over ", fig), {
    spec <- fig_spec(fig)
    tw <- 1.15 * spec$box[3]
    doc <- fig_xml(spec, tw)
    expect_equal(text_state(doc), "free")
    shapes <- all_wsp(doc)
    expect_length(shapes, 2L)
    box <- text_boxes(doc)[[1]]
    fig_wsp <- purrr::detect(as.list(shapes), function(s) is_missing_node(xfirst(s, "./wps:txbx")))
    expect_false(is.null(fig_wsp))
    expect_true(is_missing_node(xfirst(fig_wsp, "./wps:txbx")))
    # centred, so written wider and wrapped about its centre (X3)
    expect_equal(body_pr(box)[["wrap"]], "square")
    expect_equal(shape_paragraph_texts(box), "Label")
    # in the same Word group as the figure
    expect_equal(xml2::xml_path(xml2::xml_parent(box)),
                 xml2::xml_path(xml2::xml_parent(fig_wsp)))
    expect_equal(xml2::xml_name(xml2::xml_parent(box)), "grpSp")
    # the scene
    items <- build_scene(fig_render(spec, tw))$items
    tx <- texts_of(items)
    expect_equal(nrow(tx), 1L)
    expect_equal(tx$text[[1]]$placement, "free")
    expect_false(tx$text[[1]]$wrap)
    sh <- shapes_of(items)
    expect_false(any(has_text(sh)))
    expect_equal(sh$label, "")
    expect_equal(tx$parent, sh$parent)
    expect_false(is.na(tx$parent))
  })
}

for (fig in c("ellipse", "diamond", "hexagon")) {
  test_that(paste0("W2: text too wide for the text rectangle but not the box is a freeform ", fig), {
    spec <- fig_spec(fig)
    avail <- fig_share(fig) * spec$box[3]
    tw <- 1.15 * avail
    doc <- fig_xml(spec, tw)
    expect_equal(text_state(doc), "wrapped")
    s <- the_wsp(doc)
    expect_true(shape_is_custom(s))
    expect_equal(shape_paragraph_texts(s), "Label")
    expect_length(text_boxes(doc), 0L)
    items <- build_scene(fig_render(spec, tw))$items
    it <- items[has_text(items), ]
    expect_equal(nrow(it), 1L)
    expect_true(it$freeform)
    expect_equal(nrow(texts_of(items)), 0L)
  })
}

test_that("W2: a figure with no text rectangle (cloud) never holds its text", {
  spec <- fig_spec("cloud")
  doc <- fig_xml(spec, 20)
  expect_equal(text_state(doc), "free")
  items <- build_scene(fig_render(spec, 20))$items
  expect_equal(texts_of(items)$text[[1]]$placement, "free")
})

test_that("W2: a rect label a little wider than its box is tight: merged, unwrapped", {
  spec <- fig_spec("rect")
  # the row is 1.04 of the box: not a fit at slack 1.04, within 10 % (no slack)
  doc <- fig_xml(spec, 1.04 * 120)
  expect_equal(text_state(doc), "tight")
  s <- the_wsp(doc)
  expect_equal(shape_paragraph_texts(s), "Label")
  expect_equal(body_pr(s)[["wrap"]], "none")
  expect_false(is_missing_node(xfirst(body_pr_node(s), "./a:noAutofit")))
  items <- build_scene(fig_render(spec, 1.04 * 120))$items
  it <- items[has_text(items), ]
  expect_equal(nrow(it), 1L)
  expect_equal(it$kind, "shape")
  expect_false(it$text[[1]]$wrap)
})

test_that("W2: rect labels at the new boundaries: 0.95 wrapped, 0.97 and 1.02 and 1.08 tight", {
  spec <- fig_spec("rect")
  expect_equal(text_state(fig_xml(spec, 0.95 * 120)), "wrapped")   # 0.95 * 1.04 = 0.988
  expect_equal(text_state(fig_xml(spec, 0.97 * 120)), "tight")     # 1.009 > 1
  expect_equal(text_state(fig_xml(spec, 1.02 * 120)), "tight")
  # the tight test uses the row without slack: 1.08 is tight (1.08 * 1.04 would not be)
  expect_equal(text_state(fig_xml(spec, 1.08 * 120)), "tight")
})

test_that("W2: a 115 x 50 hexagon (share 0.746): 0.70 of the width fits, 0.73 is a freeform, 1.05 is free", {
  spec <- fig_spec("hexagon")
  expect_equal(text_state(fig_xml(spec, 0.70 * 115)), "wrapped")   # 0.728 <= 0.746
  expect_false(shape_is_custom(the_wsp(fig_xml(spec, 0.70 * 115))))
  expect_equal(text_state(fig_xml(spec, 0.73 * 115)), "wrapped")   # 0.759 > 0.746, <= 1
  expect_true(shape_is_custom(the_wsp(fig_xml(spec, 0.73 * 115))))
  expect_equal(text_state(fig_xml(spec, 1.05 * 115)), "free")      # 1.092 > 1
})

test_that("W2: a rect label more than 10 % over its box is a free text box", {
  doc <- fig_xml(fig_spec("rect"), 1.15 * 120)
  expect_equal(text_state(doc), "free")
})

test_that("W2: tightness is for figures whose text rectangle is the box", {
  # as wide as a rect's tight label: an ellipse has no tight case, so too wide
  # for its box is a free text box
  spec <- fig_spec("ellipse")
  expect_equal(text_state(fig_xml(fig_spec("rect"), 1.04 * 120)), "tight")
  expect_equal(text_state(fig_xml(spec, 1.04 * 120)), "free")
})

test_that("W2: the same label fits at slack 1.04 and not with a font override (1.15)", {
  spec <- fig_spec("ellipse")
  avail <- 0.707 * 120
  tw <- 0.92 * avail      # 0.957 of the width at 1.04, 1.058 at 1.15
  expect_equal(text_state(fig_xml(spec, tw)), "wrapped")
  expect_false(shape_is_custom(the_wsp(fig_xml(spec, tw))))
  # with the override it no longer fits the text rectangle: a freeform (X1)
  seg <- fig_xml(spec, tw, word_font_family = "Segoe UI")
  expect_equal(text_state(seg), "wrapped")
  expect_true(shape_is_custom(the_wsp(seg)))
  # and a label that fits the box only at 1.04 is free with the override
  tw_wide <- 0.95 * 120   # 0.988 of the box at 1.04, 1.0925 at 1.15
  expect_equal(text_state(fig_xml(spec, tw_wide)), "wrapped")
  expect_equal(text_state(fig_xml(spec, tw_wide, word_font_family = "Segoe UI")), "free")
  # a scene built directly keeps the 1.04 slack
  items <- build_scene(fig_render(spec, tw))$items
  expect_equal(nrow(texts_of(items)), 0L)
})

test_that("W2: font_scale multiplies the slack, with or without a font override", {
  spec <- fig_spec("ellipse")
  avail <- 0.707 * 120
  tw <- 0.92 * avail
  expect_equal(text_state(fig_xml(spec, tw, font_scale = 1)), "wrapped")
  # 1.01 * 1.1 no longer fits the text rectangle: a freeform
  scaled <- fig_xml(spec, tw, font_scale = 1.1)
  expect_equal(text_state(scaled), "wrapped")
  expect_true(shape_is_custom(the_wsp(scaled)))
  # and 0.95 of the box is free at 1.1 (1.14 of the box)
  expect_equal(text_state(fig_xml(spec, 0.95 * 120, font_scale = 1.1)), "free")
  # smaller text needs less room: 1.05 of the width is too wide at 1.04, fine at 0.936
  tw2 <- 1.05 * avail
  expect_true(shape_is_custom(the_wsp(fig_xml(spec, tw2))))
  expect_equal(text_state(fig_xml(spec, tw2, font_scale = 0.9)), "wrapped")
  expect_false(shape_is_custom(the_wsp(fig_xml(spec, tw2, font_scale = 0.9))))
})

test_that("W2: a rect label that is wrapped at slack 1.04 may be tight or free with a font override", {
  spec <- fig_spec("rect")
  tw <- 0.95 * 120          # 0.988 at 1.04, 1.0925 at 1.15: still within 10 % of the box
  expect_equal(text_state(fig_xml(spec, tw)), "wrapped")
  expect_equal(text_state(fig_xml(spec, tw, word_font_family = "Segoe UI")), "tight")
})

test_that("W2: off-centre text in a narrow figure is a freeform with an inset", {
  spec <- fig_spec("ellipse")
  # 30 px wide, 10 px from the left edge: it fits the rectangle but leans on one
  # side, so the preset cannot hold it: a freeform whose box it fits (X1)
  off <- fig_xml(spec, 30, tx = 30)
  expect_equal(text_state(off), "wrapped")
  expect_true(shape_is_custom(the_wsp(off)))
  # a figure whose text rectangle is the whole box takes the same label with an inset
  expect_equal(text_state(fig_xml(fig_spec("rect"), 30, tx = 30)), "wrapped")
})

test_that("W2: a rect keeps its insets in full; a roundRect reduces them by 0.293 r", {
  s <- the_wsp(fig_xml(fig_spec("rect"), 40, tx = 30))
  expect_near(as.numeric(body_pr(s)[["lIns"]]), 10 * 9525, tol = 3)

  spec <- fig_spec("roundRect")
  doc <- fig_xml(spec, 40, tx = 30)
  expect_equal(text_state(doc), "wrapped")
  s <- the_wsp(doc)
  adj <- unname(shape_adj(s)["adj"])
  if (is.na(adj)) adj <- 16667
  r <- adj / 1e5 * 40
  expect_near(as.numeric(body_pr(s)[["lIns"]]), (10 - 0.293 * r) * 9525, tol = 0.01 * 9525)
  expect_lt(as.numeric(body_pr(s)[["lIns"]]), 10 * 9525 - 1000)

  # an inset smaller than the offset is written as zero, not negative
  s <- the_wsp(fig_xml(spec, 40, tx = 21))
  expect_equal(body_pr(s)[["lIns"]], "0")
})

test_that("W2: a left-aligned free text box is written as before", {
  doc <- generic_doc(list(prim_text("Free", x = 30, y = 40, w = 50, h = 20, anchor = "start")))
  box <- the_wsp(doc)
  expect_equal(xattr(xfirst(box, "./wps:cNvSpPr"), "txBox"), "1")
  expect_equal(shape_fill(box)$kind, "none")
  expect_equal(shape_ln(box)$kind, "none")
  expect_equal(body_pr(box)[["wrap"]], "none")
})

for_each_fixture("W2: no body has normAutofit, every text shape has noAutofit", function(name) {
  doc <- fixture_doc(name)
  expect_length(xfind(doc, "//wps:bodyPr/a:normAutofit"), 0L)
  for (s in as.list(xfind(doc, "//wps:wsp[wps:txbx]"))) {
    expect_false(is_missing_node(xfirst(body_pr_node(s), "./a:noAutofit")), info = shape_name(s))
  }
})

for_each_fixture("W2: a painted shape holding text is wrapped, or tight with a full-width figure",
                 function(name) {
    doc <- fixture_doc(name)
    full <- c("rect", "can", "flowChartDocument", "flowChartManualInput",
              "flowChartPunchedTape", "flowChartMagneticDisk")
    bad <- character()
    for (s in as.list(xfind(doc, "//wps:wsp[wps:txbx]"))) {
      if (identical(xattr(xfirst(s, "./wps:cNvSpPr"), "txBox"), "1")) next
      painted <- !is_missing_node(xfirst(s, paste(
        "./wps:spPr/a:solidFill | ./wps:spPr/a:gradFill | ./wps:spPr/a:pattFill",
        "| ./wps:spPr/a:ln/a:solidFill | ./wps:spPr/a:ln/a:gradFill")))
      if (!painted) next
      wrap <- body_pr(s)[["wrap"]]
      ok <- identical(wrap, "square") ||
        (identical(wrap, "none") && (shape_is_custom(s) || shape_prst(s) %in% full))
      if (!ok) bad <- c(bad, paste(shape_name(s), wrap, shape_prst(s)))
    }
    expect_equal(bad, character())
})

# A left-aligned free text box is unwrapped; a centred or right-aligned one is
# written wider and wrapped (X3).
for_each_fixture("W2: every free text box (txBox) has wrap none, or square when centred or right-aligned",
                 function(name) {
  boxes <- as.list(text_boxes(fixture_doc(name)))
  wraps <- purrr::map_chr(boxes, function(s) body_pr(s)[["wrap"]])
  aligned <- purrr::map_chr(boxes, function(s) xattr(xfirst(s, ".//w:p[1]/w:pPr/w:jc"), "w:val"))
  expect_equal(unname(wraps), unname(as.character(ifelse(aligned == "left", "none", "square"))))
})

# -- W3. Kerning ----------------------------------------------------------------

test_that("W3: every run with text carries w:kern 2, in schema order", {
  doc <- generic_doc(list(
    prim_text(NULL, x = 10, y = 10, w = 90, h = 40, rows = list(
      list(text_run("plain "), text_run("bold", bold = TRUE, italic = TRUE, underline = TRUE,
                                        color = "#FF0000", alpha = 0.5)),
      list(text_run("second", color = "#00AA00")))),
    prim_rect(10, 60, 100, 30),
    prim_text("in a rect", x = 30, y = 65, w = 60, h = 20)
  ), word_font_family = "Segoe UI")
  runs <- xfind(doc, "//w:r[w:t]")
  expect_gte(length(runs), 4L)
  for (r in as.list(runs)) expect_equal(run_kern(r), "2")
  expect_length(schema_order_problems(doc), 0L)
  # kern sits between colour and size
  rpr <- xfirst(runs[[1]], "./w:rPr")
  kids <- xml2::xml_name(xml2::xml_children(rpr))
  expect_lt(match("kern", kids), match("sz", kids))
  if ("color" %in% kids) expect_lt(match("color", kids), match("kern", kids))
})

for_each_fixture("W3: every text run has kerning on", function(name) {
  doc <- fixture_doc(name)
  runs <- xfind(doc, "//w:r[w:t]")
  vals <- purrr::map_chr(as.list(runs), run_kern)
  expect_true(all(vals == "2"), info = paste(sum(vals != "2" | is.na(vals)), "runs without"))
  expect_length(schema_order_problems(doc), 0L)
})

# -- W4. Row pitch --------------------------------------------------------------

three_rows <- function(...) {
  # three rows 24 px apart
  quietly_expected(generic_doc(list(
    prim_text(c("one", "two", "three"), x = 20, y = 10, w = 60, h = 72)), ...))
}

row_spacing <- function(doc) {
  ps <- shape_paragraphs(the_wsp(doc))
  purrr::map(as.list(ps), paragraph_spacing)
}

test_that("W4: the first row keeps single spacing, later rows are exact at the row pitch", {
  sp <- row_spacing(three_rows())
  expect_length(sp, 3L)
  expect_equal(unname(sp[[1]]), c("240", "auto"))
  for (i in 2:3) expect_equal(unname(sp[[i]]), c("360", "exact"), info = as.character(i))
})

test_that("W4: rows of different heights are spaced by their bottoms", {
  p <- prim_text(c("name", "v1", "v2"), x = 20, y = 0, w = 60, h = 93)
  boxes <- list(c(0, 38), c(42.8, 23), c(70, 23))     # top, height
  for (i in 1:3) p$rows[[i]]$bbox <- list(20, boxes[[i]][[1]], 60, boxes[[i]][[2]])
  doc <- generic_doc(list(p))
  sp <- row_spacing(doc)
  expect_equal(unname(sp[[1]]), c("240", "auto"))
  # bottoms 38, 65.8, 93: 27.8 and 27.2 px, times 15
  expect_equal(unname(sp[[2]]), c("417", "exact"))
  expect_equal(unname(sp[[3]]), c("408", "exact"))
})

test_that("W4: a one-row text keeps single spacing", {
  doc <- generic_doc(list(prim_text("alone", x = 20, y = 10, w = 60, h = 24)))
  expect_equal(unname(row_spacing(doc)[[1]]), c("240", "auto"))
})

test_that("W4: the pitch follows the page scale and font_scale", {
  half <- row_spacing(three_rows(max_scale = 0.5))
  expect_equal(unname(half[[1]]), c("240", "auto"))
  for (i in 2:3) expect_equal(unname(half[[i]]), c("180", "exact"), info = as.character(i))
  big <- row_spacing(three_rows(font_scale = 1.5))
  for (i in 2:3) expect_equal(unname(big[[i]]), c("540", "exact"), info = as.character(i))
})

test_that("W4: the line is never below 20 twips", {
  doc <- generic_doc(list(prim_text(c("a", "b"), x = 20, y = 10, w = 60, h = 2)))
  expect_equal(unname(row_spacing(doc)[[2]]), c("20", "exact"))
})

test_that("W4: rows of a text merged into a shape are spaced the same way", {
  doc <- generic_doc(list(prim_rect(0, 0, 200, 100),
                          prim_text(c("one", "two", "three"), x = 70, y = 14, w = 60, h = 72)))
  s <- the_wsp(doc)
  expect_equal(shape_paragraph_texts(s), c("one", "two", "three"))
  sp <- row_spacing(doc)
  expect_equal(unname(sp[[1]]), c("240", "auto"))
  expect_equal(unname(sp[[3]]), c("360", "exact"))
})

# -- W5. Line ends --------------------------------------------------------------

end_ln_at <- function(prim, markers, ...) {
  doc <- dml_doc(build_diagram_xml(generic_render(list(prim), markers = markers), ...)$xml)
  shape_ln(all_wsp(doc)[[1]])
}

w_line <- function(..., stroke_w = 1) {
  prim_line(10, 50, 110, 50, stroke = "#333333", stroke_w = stroke_w, ...)
}

point_end <- function(w, stroke_w = 1, ...) {
  end_ln_at(w_line(stroke_w = stroke_w, marker_end = "flowchart-v2-pointEnd"),
            list("flowchart-v2-pointEnd" = marker_arrow_point(w = w)), ...)
}

test_that("W5: an 8 px head on a 1 px line at scale 1 is med, not lg", {
  ln <- point_end(8)
  expect_equal(c(ln$tail_w, ln$tail_len), c("med", "med"))
})

test_that("W5: the class follows the drawn size over max(line width, 2 pt)", {
  # 20 px = 15 pt over 2 pt = 7.5
  expect_equal(unname(unlist(point_end(20)[c("tail_w", "tail_len")])), c("lg", "lg"))
  # a thick line: 4 px = 3 pt; a 12 px head is 9 pt; 9 / 3 = 3
  ln <- point_end(12, stroke_w = 4)
  expect_equal(c(ln$tail_w, ln$tail_len), c("med", "med"))
  # a small head: 4 px = 3 pt over 2 pt = 1.5
  expect_equal(unname(unlist(point_end(4)[c("tail_w", "tail_len")])), c("sm", "sm"))
})

test_that("W5: the class is chosen with the page scale: sm on a diagram at 0.25", {
  ln <- point_end(8, max_scale = 0.25)
  expect_equal(c(ln$tail_w, ln$tail_len), c("sm", "sm"))
})

test_that("W5: a start end is classed the same way", {
  ln <- end_ln_at(w_line(marker_start = "flowchart-v2-pointStart"),
                  list("flowchart-v2-pointStart" = marker_arrow_point_start()))
  expect_equal(c(ln$head_w, ln$head_len), c("med", "med"))
})

test_that("W5: length and width are classed separately", {
  def <- marker_def(c(0, 0, 10, 4), refX = 5, refY = 2, w = 10, h = 4, units = "userSpaceOnUse",
                    prims = list(prim_path("M0 0 L10 2 L0 4 z", fill = "#333333")))
  ln <- end_ln_at(w_line(marker_end = "my-pointEnd"), list("my-pointEnd" = def))
  # 10 px along: 7.5 / 2 = 3.75; 4 px across: 3 / 2 = 1.5
  expect_equal(c(w = ln$tail_w, len = ln$tail_len), c(w = "sm", len = "med"))
})

test_that("W5: an end whose marker gives no size is med", {
  ln <- end_ln_at(w_line(marker_end = "flowchart-v2-pointEnd"), NULL)
  expect_equal(c(ln$tail_w, ln$tail_len), c("med", "med"))
})

two_subpaths <- "M10,10 L110,10 M10,40 L110,40"

path_count <- function(prim, markers = NULL) {
  doc <- dml_doc(build_diagram_xml(generic_render(list(prim), markers = markers))$xml)
  length(custgeom_paths(all_wsp(doc)[[1]]))
}

test_that("W5: a path with a line end and two sub-paths is two a:path elements", {
  m <- list("flowchart-v2-pointEnd" = marker_arrow_point())
  p <- prim_path(two_subpaths, fill = NULL, stroke = "#333333",
                 marker_end = "flowchart-v2-pointEnd")
  expect_equal(path_count(p, m), 2L)
  doc <- dml_doc(build_diagram_xml(generic_render(list(p), markers = m))$xml)
  paths <- custgeom_paths(all_wsp(doc)[[1]])
  expect_equal(xattr(paths, "w")[[1]], xattr(paths, "w")[[2]])
  expect_equal(xattr(paths, "h")[[1]], xattr(paths, "h")[[2]])
  # a line end at the start counts too
  p2 <- prim_path(two_subpaths, fill = NULL, stroke = "#333333",
                  marker_start = "flowchart-v2-pointStart")
  expect_equal(path_count(p2, list("flowchart-v2-pointStart" = marker_arrow_point_start())), 2L)
})

test_that("W5: the same path without a line end is one a:path", {
  p <- prim_path(two_subpaths, fill = NULL, stroke = "#333333")
  expect_equal(path_count(p), 1L)
})

test_that("W5: a filled closed path with a hole and no line end stays one a:path", {
  # the inner loop runs the other way round: a real hole (two loops that wind
  # the same way are filled whole and written one a:path each, S6)
  p <- prim_path("M10,10 L110,10 L110,60 L10,60 Z M30,20 L30,50 L90,50 L90,20 Z",
                 fill = "#AAAAAA", stroke = "#333333")
  expect_equal(path_count(p), 1L)
})

# -- W6. Line widths under the floor ----------------------------------------------

line_widths <- function(widths, ...) {
  prims <- purrr::imap(widths, function(w, i) {
    prim_line(10, 10 + 20 * i, 110, 10 + 20 * i, stroke = "#333333", stroke_w = w)
  })
  doc <- generic_doc(prims, ...)
  purrr::map_dbl(as.list(all_wsp(doc)), function(s) shape_ln(s)$w)
}

test_that("W6: at scale 1 nothing changes: 1 px is 0.75 pt, 4 px is 3 pt", {
  expect_equal(line_widths(c(1, 4)), c(9525, 4 * 9525))
})

test_that("W6: a thin line is still floored at scale 1", {
  expect_equal(line_widths(0.5), 0.75 * 12700)
})

test_that("W6: at scale 0.25 the thin line is lifted to the floor and the thick one to at most twice it", {
  # a lifted line is at most twice the floor (A3): 4 px lifts to 3 pt, capped at 1.5 pt
  expect_near(line_widths(c(1, 4), max_scale = 0.25), c(9525, 2 * 9525), tol = 1)
})

test_that("W6: at scale 0.5 the 1 px line is lifted to 0.75 pt and the 4 px line to 1.5 pt", {
  expect_near(line_widths(c(1, 4), max_scale = 0.5), c(9525, 19050), tol = 1)
})

test_that("W6: a line that plain scaling puts above twice the floor keeps its scaled width", {
  # 6 px at scale 0.5 is 2.25 pt, above 2 x 0.75
  expect_near(line_widths(c(1, 6), max_scale = 0.5), c(9525, 28575), tol = 1)
})

test_that("W6: no line is above its width at scale 1", {
  # thinnest 0.2 px lifts the factor to 20; the 1 px line must not reach 5 x 9525
  expect_near(line_widths(c(0.2, 1), max_scale = 0.25), c(9525, 9525), tol = 1)
})

test_that("W6: min_stroke_pt = 0 is plain scaling", {
  expect_near(line_widths(c(1, 4), max_scale = 0.25, min_stroke_pt = 0),
              c(1, 4) * 9525 * 0.25, tol = 1)
})

test_that("W6: a different floor applies to the thinnest line and scales the rest", {
  # floor 1.5 pt at scale 0.5: 1 px would be 0.375 pt; f = 1.5 / 0.375 = 4;
  # 4 px: min(3, 3 * 0.5 * 4 = 6) = 3 pt
  expect_near(line_widths(c(1, 4), max_scale = 0.5, min_stroke_pt = 1.5),
              c(1.5, 3) * 12700, tol = 1)
})

# -- W7. Gradients with see-through stops --------------------------------------------

alpha_grad <- function(a1 = 0.5, c1 = "#FF0000", a2 = 1, c2 = "#0000FF") {
  linear_grad(c(20, 0), c(120, 0), list(grad_stop(0, c1, a1), grad_stop(1, c2, a2)))
}

three_rects <- function(grad_prim, ...) {
  generic_doc(list(prim_rect(10, 10, 60, 30, fill = "#00FF00"),
                   grad_prim,
                   prim_rect(130, 10, 60, 30, fill = "#FFFF00")), ...)
}

grad_rect_prim <- function(grad, ...) prim_rect(20, 50, 100, 40, fill_grad = grad, ...)

test_that("W7: stops with alpha below 1 are blended over white and lose a:alpha", {
  doc <- three_rects(grad_rect_prim(alpha_grad()))
  expect_length(xfind(doc, "//a:gs//a:alpha"), 0L)
  g <- grad_of(shape_sppr(all_wsp(doc)[[1]]))
  expect_false(is.null(g))
  # (a two-stop linear gradient also has a middle stop, L3)
  expect_equal(g$stops$color[c(1, 3)], c("FF8080", "0000FF"))
  expect_true(all(is.na(g$stops$alpha)))
})

test_that("W7: the blend is c * a + 255 * (1 - a) per channel, rounded", {
  doc <- three_rects(grad_rect_prim(alpha_grad(a1 = 0.25, c1 = "#0000FF", a2 = 0.75, c2 = "#102030")))
  g <- grad_of(shape_sppr(all_wsp(doc)[[1]]))
  blend <- function(rgb, a) sprintf("%02X", as.integer(round(rgb * a + 255 * (1 - a))))
  expect_equal(g$stops$color[[1]], paste0(blend(c(0, 0, 255), 0.25), collapse = ""))
  expect_equal(g$stops$color[[3]], paste0(blend(c(16, 32, 48), 0.75), collapse = ""))
})

test_that("W7: the item moves to the front of its siblings, keeping the others' order", {
  doc <- three_rects(grad_rect_prim(alpha_grad()))
  shapes <- as.list(all_wsp(doc))
  expect_length(shapes, 3L)
  expect_false(is.null(grad_of(shape_sppr(shapes[[1]]))))
  expect_equal(shape_fill(shapes[[2]])$color, "00FF00")
  expect_equal(shape_fill(shapes[[3]])$color, "FFFF00")
})

test_that("W7: a see-through line gradient is blended too, and the item moves", {
  g <- alpha_grad(a1 = 0.5, c1 = "#000000")
  p <- prim_rect(20, 50, 100, 40, fill = "#CCCCCC", stroke_grad = g, stroke_w = 3)
  doc <- three_rects(p)
  expect_length(xfind(doc, "//a:gs//a:alpha"), 0L)
  shapes <- as.list(all_wsp(doc))
  ln <- grad_of(xfirst(shapes[[1]], "./wps:spPr/a:ln"))
  expect_false(is.null(ln))
  expect_equal(ln$stops$color[[1]], "808080")
  expect_equal(shape_fill(shapes[[1]])$color, "CCCCCC")
})

test_that("W7: a gradient whose stops are all opaque is untouched and stays in place", {
  doc <- three_rects(grad_rect_prim(alpha_grad(a1 = 1)))
  shapes <- as.list(all_wsp(doc))
  expect_equal(shape_fill(shapes[[1]])$color, "00FF00")
  g <- grad_of(shape_sppr(shapes[[2]]))
  expect_false(is.null(g))
  expect_equal(g$stops$color[c(1, 3)], c("FF0000", "0000FF"))
  expect_equal(shape_fill(shapes[[3]])$color, "FFFF00")
})

test_that("W7: a solid colour with alpha is untouched", {
  doc <- three_rects(prim_rect(20, 50, 100, 40, fill = "#FF0000", fill_a = 0.5))
  shapes <- as.list(all_wsp(doc))
  expect_equal(shape_fill(shapes[[1]])$color, "00FF00")
  expect_equal(shape_fill(shapes[[2]])$alpha, 50000)
})

test_that("W7: the schema order of a blended gradient is valid", {
  expect_length(schema_order_problems(three_rects(grad_rect_prim(alpha_grad()))), 0L)
})

for_each_fixture("W7: no gradient stop carries a:alpha", function(name) {
  expect_length(xfind(fixture_doc(name), "//a:gs//a:alpha"), 0L)
})
