# Nothing lost, hidden or misfiled (rules S1 to S10 of contract-structure.md;
# S5 to S6 and S11 also have bridge tests in tests/node/bridge-structure.test.mjs).
# Hand-built renders, prims in paint order, at page scale 1 (1 px = 15 twips).
#
# Interface readings (the spec leaves them open):
#   - S2: "free text" is an item of kind "text" painted after the covering
#     piece. A rotated filled rect (matrix m) stands for the rotated diamond.
#   - S3: a marker's `orient` is a JSON number for an angle. A marker drawn as
#     shapes is `mermaid:marker:<id>`, a lone one ungrouped (existing rule).
#   - S4: units of one id are told apart by their DOM serial `n` (anc_g()).
#   - S5: a run of the bridge may carry its own `spacing` (a field of the run
#     beside `t`, `bold`); the scene's run table has the column `spacing`,
#     taken from the run when it has one, else from its row, else 0.
#   - S6: the prim's field is `fill_rule` ("nonzero" | "evenodd"); the scene
#     item column is `fill_rule` (chr). The a:path elements are counted with
#     custgeom_paths(); each must have w and h equal to its siblings'.
#   - S7: "drawn from its real outline" is read as: the node's scene item has
#     prst NA and a path; no item of kind "text" is left over a preset.
#   - S8: the arc is an item of kind "shape" named "mermaid:shape", prst NA,
#     no fill, closed FALSE, a child of the node's group (the node unit's
#     group `mermaid:node:<id>`) after the preset item, which keeps the label.
#   - S10: rows' boxes are the row `bbox`es of the prim; the text prim's own
#     box is their union; `align` and the left (right) inset are read from the
#     scene's text body. The edge tolerance is taken as 1 px (rows agree
#     exactly in the tests).

# -- S1. Boxes of different paint are not one box ---------------------------------

test_that("S1: a ZenUML frame (#666 box with a white one 1 px inside) is two shapes", {
  outer <- prim_rect(10, 10, 200, 100, rx = 4, fill = "#666666", stroke = "#666666")
  inner <- prim_rect(11, 11, 198, 98, rx = 4, fill = "#FFFFFF", stroke = "#CCCCCC")
  items <- generic_items(in_g(list(outer, inner), n = 5))
  s <- shapes_of(items)
  expect_equal(nrow(s), 2L)
  expect_equal(s$fill, c("666666", "FFFFFF"))
  expect_near(box_of(s[1, ]), c(10, 10, 200, 100), tol = 0.01)
  expect_near(box_of(s[2, ]), c(11, 11, 198, 98), tol = 0.01)
})

test_that("S1: filled boxes that differ in alpha alone are two shapes", {
  a <- prim_rect(10, 10, 200, 100, fill = "#AA0000", fill_a = 0.5, stroke = NULL)
  b <- prim_rect(10, 10, 200, 100, fill = "#AA0000", fill_a = 1, stroke = NULL)
  expect_equal(nrow(shapes_of(generic_items(in_g(list(a, b), n = 5)))), 2L)
})

test_that("S1: coinciding boxes with the same fill colour and alpha still fold", {
  a <- prim_rect(10, 10, 200, 100, fill = "#ABCDEF", stroke = NULL)
  b <- prim_rect(10, 10, 200, 100, fill = "#ABCDEF", stroke = "#123456")
  items <- generic_items(in_g(list(a, b), n = 5))
  expect_equal(nrow(shapes_of(items)), 1L)
  expect_equal(shapes_of(items)$fill, "ABCDEF")
})

test_that("S1: a stroke-only outline over a filled box of the same size still folds", {
  a <- prim_rect(10, 10, 200, 100, fill = "#ABCDEF", stroke = NULL)
  b <- prim_rect(10, 10, 200, 100, fill = NULL, stroke = "#FF0000")
  s <- shapes_of(generic_items(in_g(list(a, b), n = 5)))
  expect_equal(nrow(s), 1L)
  expect_equal(c(s$fill, s$stroke), c("ABCDEF", "FF0000"))
})

# -- S2. A label is not put into a shape that something covers --------------------

# The 300 x 40 strip (a Gantt section) in a 300 x 100 drawing.
strip <- function() prim_rect(0, 0, 300, 40, fill = "#EEEEEE", stroke = NULL)
s2_items <- function(...) generic_items(list(...), viewBox = c(0, 0, 300, 100))

label_of <- function(items, fill) items$label[!is.na(items$fill) & items$fill == fill]

test_that("S2: a label under a task bar painted after the strip is free, drawn after the bar", {
  # strip holds the text (centre (140, 20)); the bar (150..180) is painted
  # after the strip, before the text, and overlaps its box (90..190)
  items <- s2_items(strip(),
                    prim_rect(150, 10, 30, 20, fill = "#8888FF", stroke = NULL),
                    prim_text("Task label", x = 90, y = 12, w = 100, h = 16))
  expect_equal(nrow(items), 3L)
  expect_identical(label_of(items, "EEEEEE"), "")
  expect_identical(label_of(items, "8888FF"), "")
  expect_identical(texts_of(items)$label, "Task label")
  expect_true(isTRUE(which(items$kind == "text")[1] > which(items$fill %in% "8888FF")[1]))
})

test_that("S2: a label whose own bar is the later piece merges into that bar", {
  items <- s2_items(strip(),
                    prim_rect(80, 10, 60, 20, fill = "#8888FF", stroke = NULL),
                    prim_text("T", x = 90, y = 12, w = 40, h = 16))
  expect_equal(nrow(items), 2L)
  expect_identical(label_of(items, "8888FF"), "T")
  expect_identical(label_of(items, "EEEEEE"), "")
})

test_that("S2: a stroke-only edge painted between does not block", {
  items <- s2_items(strip(),
                    prim_line(10, 20, 290, 20, stroke = "#333333"),
                    prim_text("T", x = 110, y = 12, w = 40, h = 16))
  expect_equal(nrow(items), 2L)
  expect_identical(label_of(items, "EEEEEE"), "T")
  expect_equal(nrow(texts_of(items)), 0L)
})

test_that("S2: a filled piece that does not overlap the text does not block", {
  items <- s2_items(strip(),
                    prim_rect(200, 10, 60, 20, fill = "#8888FF", stroke = NULL),
                    prim_text("T", x = 20, y = 12, w = 50, h = 16, anchor = "start"))
  expect_identical(label_of(items, "EEEEEE"), "T")
  expect_equal(nrow(texts_of(items)), 0L)
})

test_that("S2: a rotated diamond (it cannot take text) over the strip blocks it", {
  # 14 x 14 square turned 45 degrees about (150, 20): m = (c, s, -s, c, e, f)
  k <- sqrt(0.5)
  m <- c(k, k, -k, k, 150 - k * 150 + k * 20, 20 - k * 150 - k * 20)
  items <- s2_items(strip(),
                    prim_rect(143, 13, 14, 14, m = m, fill = "#CC0000", stroke = NULL),
                    prim_text("Mile", x = 135, y = 12, w = 30, h = 16))
  expect_identical(label_of(items, "EEEEEE"), "")
  expect_identical(texts_of(items)$label, "Mile")
  expect_true(isTRUE(which(items$kind == "text")[1] > which(items$fill %in% "CC0000")[1]))
})

test_that("S2: a quadrant point painted over the quadrant, before its label, blocks it", {
  # point circle (100, 106) r 6 covers x 94..106, y 100..112; label 80..120 x
  # 100..112 is held by the quadrant, not by the circle
  items <- generic_items(list(
    prim_rect(0, 0, 200, 200, fill = "#ECECFF", stroke = NULL),
    prim_ellipse(100, 106, 6, fill = "#FF0000", stroke = NULL),
    prim_text("Point", x = 80, y = 100, w = 40, h = 12)
  ), viewBox = c(0, 0, 200, 200))
  expect_identical(label_of(items, "ECECFF"), "")
  expect_identical(texts_of(items)$label, "Point")
  expect_true(isTRUE(which(items$kind == "text")[1] > which(items$fill %in% "FF0000")[1]))
})

test_that("S2: a picture painted between blocks the strip too", {
  items <- s2_items(strip(),
                    prim_image(140, 10, 20, 20, png = png_1x1_uri()),
                    prim_text("T", x = 110, y = 12, w = 60, h = 16))
  expect_identical(label_of(items, "EEEEEE"), "")
  expect_identical(texts_of(items)$label, "T")
})

# -- S3. A marker on a line of no length is drawn ----------------------------------

# The points of a custom path, Z rows dropped, as a 2-column matrix (empty for no shape).
marker_points <- function(s) {
  if (nrow(s) == 0L || is.null(s$path[[1]])) return(matrix(numeric(), 0L, 2L))
  p <- s$path[[1]]
  p <- p[p$cmd != "Z", ]
  cbind(p$x, p$y)
}

s3_items <- function(line, def, id = "my-arrow") {
  generic_items(list(line), markers = stats::setNames(list(def), id))
}

test_that("S3: a zero-length line with a numeric orient is its marker shape, turned by that angle", {
  # marker_arrow_point: content (0,0), (10,5), (0,10), refX/refY 5/5, scale
  # 8 / 10 = 0.8 -> (-4,-4), (4,0), (-4,4) about the end; orient 90 maps
  # (x, y) to (-y, x): (4,-4), (0,4), (-4,-4); the line is at (50, 50)
  dot <- prim_line(50, 50, 50, 50, stroke = "#333333", marker_end = "my-arrow")
  items <- s3_items(dot, marker_arrow_point(orient = 90))
  expect_equal(sum(items$kind == "line"), 0L)
  s <- markers_named(items, "my-arrow")
  expect_equal(nrow(s), 1L)
  expect_equal(nrow(items), 1L)
  expect_equal(s$kind, "shape")
  p <- marker_points(s)
  expect_near(p[order(p[, 1], p[, 2]), ],
              rbind(c(46, 46), c(50, 54), c(54, 46))[order(c(46, 50, 54), c(46, 54, 46)), ],
              tol = 0.05)
})

test_that("S3: a zero-length line with a known marker and orient auto is drawn as shapes too", {
  dot <- prim_line(50, 50, 50, 50, stroke = "#333333", marker_end = "my-arrow")
  items <- s3_items(dot, marker_arrow_point())
  expect_equal(sum(items$kind == "line"), 0L)
  expect_equal(nrow(markers_named(items, "my-arrow")), 1L)
})

test_that("S3: a numeric orient on a line of length makes the end shapes, not a Word end", {
  line <- prim_line(10, 50, 110, 50, stroke = "#333333", marker_end = "my-arrow")
  items <- s3_items(line, marker_arrow_point(orient = 90))
  expect_equal(nrow(markers_named(items, "my-arrow")), 1L)
  ln <- lines_of(items)
  expect_equal(nrow(ln), 1L)
  expect_equal(ln$tail, "none")
  # the arrow turned 90 degrees at the path end (110, 50)
  p <- marker_points(markers_named(items, "my-arrow"))
  expect_near(p[order(p[, 1], p[, 2]), ],
              rbind(c(106, 46), c(110, 54), c(114, 46))[order(c(106, 110, 114), c(46, 54, 46)), ],
              tol = 0.05)
})

test_that("S3: auto and auto-start-reverse markers on lines of length are unchanged", {
  for (o in c("auto", "auto-start-reverse")) {
    line <- prim_line(10, 50, 110, 50, stroke = "#333333", marker_end = "my-arrow")
    items <- s3_items(line, marker_arrow_point(orient = o))
    expect_equal(nrow(marker_rows(items)), 0L, info = o)
    expect_equal(lines_of(items)$tail, "triangle", info = o)
  }
})

# -- S4. Nodes that share an id each keep their own data ----------------------------

s4_card <- function(serial, box) {
  anc <- c(anc_root(), list(anc_g(serial, cls = "node", unit = unit_node("C"))))
  list(prim_rect(box[1], box[2], box[3], box[4], anc = anc),
       prim_text("card", x = box[1] + (box[3] - 30) / 2, y = box[2] + (box[4] - 12) / 2,
                 w = 30, h = 12, anc = anc_label(anc)))
}

s4_columns <- function() {
  list(prim_rect(5, 5, 140, 90, anc = anc_cluster("S1"), fill = "#FFFFDE"),
       prim_rect(155, 5, 140, 90, anc = anc_cluster("S2"), fill = "#DEFFFF"))
}

test_that("S4: two units with one id take the parents of the two db nodes with that id, in order", {
  db <- mini_db(list(
    db_node("S1", shape = "rect", dom_id = NULL, is_group = TRUE),
    db_node("S2", shape = "rect", dom_id = NULL, is_group = TRUE),
    db_node("C", dom_id = "flowchart-C-0", parent = "S1"),
    db_node("C", dom_id = "flowchart-C-1", parent = "S2")))
  items <- build_scene(mini_render(
    c(s4_columns(), s4_card(21, c(20, 30, 60, 30)), s4_card(22, c(170, 30, 60, 30))),
    db = db, viewBox = c(0, 0, 300, 100)))$items
  expect_equal(items$parent[!is.na(items$name) & items$name == node_name("C")],
               c("mermaid:subgraph:S1", "mermaid:subgraph:S2"))
})

test_that("S4: with fewer db nodes than units, the extra unit takes the last one", {
  db <- mini_db(list(
    db_node("S1", shape = "rect", dom_id = NULL, is_group = TRUE),
    db_node("S2", shape = "rect", dom_id = NULL, is_group = TRUE),
    db_node("C", dom_id = "flowchart-C-0", parent = "S1"),
    db_node("C", dom_id = "flowchart-C-1", parent = "S2")))
  items <- build_scene(mini_render(
    c(s4_columns(), s4_card(21, c(20, 30, 60, 30)), s4_card(22, c(170, 10, 60, 20)),
      s4_card(23, c(170, 60, 60, 20))),
    db = db, viewBox = c(0, 0, 300, 100)))$items
  expect_equal(items$parent[!is.na(items$name) & items$name == node_name("C")],
               c("mermaid:subgraph:S1", "mermaid:subgraph:S2", "mermaid:subgraph:S2"))
})

# -- S5. The gap for an inline icon is kept ------------------------------------------

# A one-row text, runs as given (a run's `spacing` is set where a list(t, spacing)
# is given), the row 100 px wide centred on x = 100 (the body centre of
# the rect 20..180's).
s5_runs <- function(...) {
  purrr::map(list(...), function(r) {
    run <- text_run(r[[1]])
    if (length(r) > 1L) run$spacing <- r[[2]]
    run
  })
}
s5_text <- function(runs, row_spacing = NULL, x = 50, w = 100) {
  p <- prim_text(rows = list(runs), x = x, y = 40, w = w, h = 20)
  if (!is.null(row_spacing)) p$rows[[1]]$spacing <- row_spacing
  p
}
s5_in_rect <- function(text) {
  quietly_expected(generic_doc(list(prim_rect(20, 20, 160, 60), text), viewBox = c(0, 0, 200, 100)))
}
s5_col <- function(items) items$text[[1]]$rows[[1]][["spacing"]]
s5_vals <- function(doc) purrr::map_dbl(as.list(xfind(doc, "//w:r[w:t]")), run_char_spacing)

test_that("S5: a run's own spacing is in the scene's spacing column, the other runs have 0", {
  items <- generic_items(list(s5_text(s5_runs("A", list(" ", 17.6), "perhaps?"))))
  tbl <- items$text[[1]]$rows[[1]]
  expect_equal(tbl$t, c("A", " ", "perhaps?"))
  expect_equal(tbl[["spacing"]], c(0, 17.6, 0))
})

test_that("S5: a run's own spacing takes precedence over its row's", {
  items <- generic_items(list(s5_text(s5_runs("A", list(" ", 17.6), "perhaps?"),
                                      row_spacing = -0.4)))
  expect_equal(s5_col(items), c(-0.4, 17.6, -0.4))
})

test_that("S5: only the space run gets w:spacing (17.6 px * 15 = 264 twips)", {
  doc <- generic_doc(list(s5_text(s5_runs("A", list(" ", 17.6), "perhaps?"))))
  expect_equal(s5_vals(doc), c(NA, 264, NA))
  expect_length(schema_order_problems(doc), 0L)
})

test_that("S5: the row's spacing still applies to runs with none of their own", {
  # -0.4 px -> -6 twips
  doc <- generic_doc(list(s5_text(s5_runs("A", list(" ", 17.6), "perhaps?"), row_spacing = -0.4)))
  expect_equal(s5_vals(doc), c(-6, 264, -6))
})

test_that("S5: the indent correction is taken from the last run: a widened space inside a row changes none", {
  doc <- s5_in_rect(s5_text(s5_runs("A", list(" ", 17.6), "perhaps?")))
  expect_equal(unname(doc_indents(doc)), rbind(c(0, 0)))
})

test_that("S5: a centred row whose last run is widened takes the left indent from it", {
  # +1 px = 15 twips
  doc <- s5_in_rect(s5_text(s5_runs("ab", list("cd", 1))))
  expect_equal(unname(doc_indents(doc)), rbind(c(15, 0)))
})

test_that("S5: a first run's spacing alone gives no indent", {
  doc <- s5_in_rect(s5_text(s5_runs(list("ab", 1), "cd")))
  expect_equal(unname(doc_indents(doc)), rbind(c(0, 0)))
})

test_that("S5: a squeezed last run adds its size to the right indent", {
  doc <- s5_in_rect(s5_text(s5_runs("ab", list("cd", -1))))
  expect_equal(unname(doc_indents(doc)), rbind(c(0, 15)))
})

# -- S6. Outlines that overlap themselves are filled whole ----------------------------

with_rule <- function(p, rule) {
  p$fill_rule <- rule
  p
}

# Two closed rectangles, the inner traced first. Clockwise on screen (y down).
two_loops_same <- "M30,30 L70,30 L70,50 L30,50 Z M20,20 L80,20 L80,60 L20,60 Z"
# An outer clockwise and an inner counter-clockwise: a real hole.
hole <- "M20,20 L80,20 L80,60 L20,60 Z M30,30 L30,50 L70,50 L70,30 Z"

s6_paths <- function(d, rule = NULL, fill = "#ECECFF") {
  p <- prim_path(d, fill = fill, stroke = if (is.null(fill)) "#9370DB" else NULL)
  if (!is.null(rule)) p <- with_rule(p, rule)
  doc <- generic_doc(list(p))
  custgeom_paths(the_wsp(doc))
}

test_that("S6: the scene item carries fill_rule, nonzero when the prim gives none", {
  a <- generic_items(list(prim_path(two_loops_same, fill = "#ECECFF")))
  expect_true("fill_rule" %in% names(a))
  expect_identical(a$fill_rule, "nonzero")
  b <- generic_items(list(with_rule(prim_path(two_loops_same, fill = "#ECECFF"), "evenodd")))
  expect_identical(b$fill_rule, "evenodd")
  d <- generic_items(list(with_rule(prim_path(two_loops_same, fill = "#ECECFF"), "nonzero")))
  expect_identical(d$fill_rule, "nonzero")
})

test_that("S6: same-winding loops filled nonzero are one a:path each, with the same w and h", {
  for (rule in list(NULL, "nonzero")) {
    paths <- s6_paths(two_loops_same, rule)
    expect_length(paths, 2L)
    expect_equal(xattr(paths[[1]], "w"), xattr(paths[[2]], "w"))
    expect_equal(xattr(paths[[1]], "h"), xattr(paths[[2]], "h"))
    # each holds one sub-path
    expect_equal(purrr::map_int(as.list(paths), function(p) length(xfind(p, "./a:moveTo"))),
                 c(1L, 1L))
  }
})

test_that("S6: three same-winding loops are three paths", {
  d <- paste(two_loops_same, "M40,35 L60,35 L60,45 L40,45 Z")
  expect_length(s6_paths(d), 3L)
})

test_that("S6: a real hole (mixed windings) stays one a:path", {
  expect_length(s6_paths(hole), 1L)
})

test_that("S6: even-odd stays one a:path", {
  expect_length(s6_paths(two_loops_same, "evenodd"), 1L)
})

test_that("S6: an unfilled outline is not split", {
  expect_length(s6_paths(two_loops_same, fill = NULL), 1L)
})

# -- S7. Presets that mislead are drawn from Mermaid's outline ------------------------

test_that("S7: the three misleading presets are out of the registry", {
  reg <- shape_registry()
  gone <- c("bolt", "com-link", "lightning-bolt", "h-cyl", "das", "horizontal-cylinder",
            "docs", "documents", "st-doc", "stacked-document")
  expect_false(any(gone %in% reg$shape), info = paste(intersect(gone, reg$shape), collapse = ", "))
  expect_false(any(c("lightningBolt", "flowChartMagneticDrum", "flowChartMultidocument") %in% reg$prst))
  # the conditional ones are still there
  expect_true(all(c("subroutine", "stored-data", "display") %in% reg$shape))
})

pentagon <- function() prim_poly(list(c(70, 10), c(120, 40), c(100, 90), c(40, 90), c(20, 40)))

test_that("S7: bolt, h-cyl and docs nodes are custom geometry from the outline", {
  for (s in c("bolt", "com-link", "lightning-bolt", "h-cyl", "das", "horizontal-cylinder",
              "docs", "documents", "st-doc", "stacked-document")) {
    items <- build_scene(one_node_render(s, pentagon()))$items
    it <- item_named(items, node_name("X"))
    expect_equal(nrow(it), 1L, info = s)
    expect_true(is.na(it$prst), info = s)
    expect_false(is.null(it$path[[1]]), info = s)
    doc <- dml_doc(build_diagram_xml(one_node_render(s, pentagon()))$xml)
    expect_true(shape_is_custom(shape_named(doc, node_name("X"))), info = s)
  }
})

# A node of db shape `shape` drawn as a pentagon (box 20..120 x 10..90, centre
# (70, 50)) with a label `tw` px wide. Text rectangle widths (slack 1.04):
# subroutine 0.75 * 100 = 75 (60 needs 62.4: fits; 80 needs 83.2: does not);
# stored data and display 0.667 * 100 = 66.7 (50 needs 52: fits; 75 needs 78).
s7_render <- function(shape, tw) {
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  p <- pentagon()
  p$anc <- anc
  txt <- prim_text("Label", x = 70 - tw / 2, y = 42, w = tw, h = 16, anc = anc_label(anc))
  mini_render(list(p, txt), viewBox = c(0, 0, 140, 100),
              db = mini_db(list(db_node("X", shape = shape, dom_id = dom, label = "Label"))))
}

conditional <- list(
  subroutine = list(names = c("subroutine", "fr-rect"), prst = "flowChartPredefinedProcess",
                    fit = 60, wide = 80),
  stored = list(names = c("stored-data", "bow-rect"), prst = "flowChartOnlineStorage",
                fit = 50, wide = 75),
  display = list(names = c("display", "curv-trap"), prst = "flowChartDisplay",
                 fit = 50, wide = 75)
)

test_that("S7: a subroutine, stored data or display whose label fits the text rectangle keeps its preset", {
  for (cs in conditional) {
    for (s in cs$names) {
      items <- build_scene(s7_render(s, cs$fit))$items
      expect_equal(items$prst[items$kind == "shape"], cs$prst, info = s)
      expect_equal(sum(items$kind == "text"), 0L, info = s)
    }
  }
})

test_that("S7: one whose label is wider than the text rectangle is custom geometry, with no free text over a preset", {
  for (cs in conditional) {
    for (s in cs$names) {
      items <- build_scene(s7_render(s, cs$wide))$items
      sh <- shapes_of(items)
      expect_equal(nrow(sh), 1L, info = s)
      expect_true(is.na(sh$prst), info = s)
      expect_false(is.null(sh$path[[1]]), info = s)
      expect_false(cs$prst %in% items$prst, info = s)
      expect_equal(sum(items$kind == "text"), 0L, info = s)
      doc <- dml_doc(build_diagram_xml(s7_render(s, cs$wide))$xml)
      expect_false(cs$prst %in% xattr(xfind(doc, "//a:prstGeom"), "prst"), info = s)
    }
  }
})

# -- S8. The lined cylinder keeps its line ---------------------------------------------

# Mermaid's lined cylinder: the cylinder's outline, then the second arc.
lined_cyl_d <- paste("M20,25 a40,5 0 0,0 80,0 a40,5 0 0,0 -80,0 l0,30 a40,5 0 0,0 80,0 l0,-30",
                     "M20,32 a40,5 0 0,0 80,0")
lined_cyl <- function() prim_path(lined_cyl_d, bbox = c(20, 20, 80, 40), fill = "#ECECFF",
                                  stroke = "#9370DB", stroke_w = 1.3)

test_that("S8: lin-cyl keeps the preset, and the arc is a line item after it in the node's group", {
  for (s in c("lin-cyl", "disk", "lined-cylinder")) {
    items <- build_scene(one_node_render(s, lined_cyl()))$items
    g <- one_item(items, node_name("X"))
    expect_equal(g$kind, "group", info = s)
    kids <- children_of(items, node_name("X"))
    expect_equal(nrow(kids), 2L, info = s)
    expect_equal(kids$prst[[1]], "flowChartMagneticDisk", info = s)
    expect_identical(kids$label[[1]], "Label", info = s)
    arc <- kids[2, ]
    expect_equal(arc$name, "mermaid:shape", info = s)
    expect_equal(arc$kind, "shape", info = s)
    expect_true(is.na(arc$prst), info = s)
    expect_true(is.na(arc$fill), info = s)
    expect_false(arc$closed, info = s)
    expect_equal(arc$stroke, "9370DB", info = s)
    expect_equal(arc$stroke_w, 1.3, info = s)
    expect_identical(arc$label, "", info = s)
    p <- arc$path[[1]]
    p <- p[p$cmd != "Z", ]
    expect_near(c(p$x[[1]], p$y[[1]]), c(20, 32), tol = 0.05, info = s)
    expect_near(c(p$x[[nrow(p)]], p$y[[nrow(p)]]), c(100, 32), tol = 0.05, info = s)
  }
})

test_that("S8: in the XML the node group holds the preset and the arc as custom geometry", {
  doc <- dml_doc(build_diagram_xml(one_node_render("lin-cyl", lined_cyl()))$xml)
  node <- shape_named(doc, node_name("X"))
  expect_true(is_group_node(node))
  kids <- xfind(node, "./wps:wsp")
  expect_length(kids, 2L)
  expect_equal(shape_prst(kids[[1]]), "flowChartMagneticDisk")
  expect_true(shape_is_custom(kids[[2]]))
  expect_equal(shape_paragraph_texts(kids[[1]]), "Label")
})

test_that("S8: a lined cylinder drawn with no second arc is a lone preset, as before", {
  box_path <- prim_path("M20,20 L120,20 L120,60 L20,60 Z")
  items <- build_scene(one_node_render("lin-cyl", box_path))$items
  expect_equal(nrow(items), 1L)
  expect_equal(items$prst, "flowChartMagneticDisk")
})

# -- S9. Centred means within 2 px -----------------------------------------------------

# A 200 x 100 rect (tolerance 4 px before, 2 px now) holding a 40 px SVG text
# whose centre is `off` px right of the rect's centre.
s9_rect <- function(off) {
  items <- generic_items(list(
    prim_rect(0, 0, 200, 100),
    prim_text("t", x = 80 + off, y = 40, w = 40, h = 20, anchor = "middle", html = FALSE)
  ), viewBox = c(0, 0, 400, 200))
  expect_equal(nrow(items), 1L)
  items$text[[1]]
}

test_that("S9: 3 px off centre in a rect gets an inset on the side it leans away from", {
  r <- s9_rect(3)
  expect_equal(r$placement, "inset")
  expect_equal(r$align, "center")
  expect_near(r$insets[c(1, 3)], c(6, 0), tol = 1e-9)
  l <- s9_rect(-3)
  expect_equal(l$placement, "inset")
  expect_near(l$insets[c(1, 3)], c(0, 6), tol = 1e-9)
})

test_that("S9: 1.5 px off centre in a rect stays centred", {
  r <- s9_rect(1.5)
  expect_equal(r$placement, "centre")
  expect_equal(r$insets, c(0, 0, 0, 0))
})

test_that("S9: 3 px off centre in a diamond (a narrower text rectangle) stays centred", {
  # diamond box 20..220 x 20..120, centre (120, 70); text 40 x 16 at 3 px right
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  d <- prim_poly(list(c(120, 20), c(220, 70), c(120, 120), c(20, 70)))
  d$anc <- anc
  txt <- prim_text("Label", x = 120 - 20 + 3, y = 62, w = 40, h = 16, anc = anc_label(anc))
  items <- build_scene(mini_render(list(d, txt), viewBox = c(0, 0, 240, 140),
                                   db = mini_db(list(db_node("X", shape = "diamond", dom_id = dom)))))$items
  expect_equal(items$prst[items$kind == "shape"], "diamond")
  tx <- items$text[has_text(items)][[1]]
  expect_equal(tx$placement, "centre")
  expect_equal(tx$insets, c(0, 0, 0, 0))
})

# -- S10. Rows that share an edge are aligned to it ------------------------------------

# A two-row HTML text in the rect 0..200 x 0..100, the rows' boxes (left edges
# `lefts`, widths `widths`) at the given heights; the prim's box is their union.
s10_text <- function(lefts, widths) {
  p <- prim_text(c("short", "a longer row"), x = min(lefts), y = 30, w = max(lefts + widths) - min(lefts),
                 h = 40)
  for (i in 1:2) {
    p$rows[[i]]$bbox[[1]] <- lefts[[i]]
    p$rows[[i]]$bbox[[3]] <- widths[[i]]
  }
  p
}
s10_body <- function(p) {
  items <- generic_items(list(prim_rect(0, 0, 200, 100), p))
  expect_equal(nrow(items), 1L)
  items$text[[1]]
}

test_that("S10: rows of different widths on one left edge are left-aligned, whatever the union's centre", {
  # union 40..160 is centred on the rect's centre 100; the left edge is 40
  tx <- s10_body(s10_text(c(40, 40), c(60, 120)))
  expect_equal(tx$align, "left")
  expect_near(tx$insets[c(1, 3)], c(40, 0), tol = 1e-6)
  # the same off centre: union 20..140
  tx <- s10_body(s10_text(c(20, 20), c(60, 120)))
  expect_equal(tx$align, "left")
  expect_near(tx$insets[c(1, 3)], c(20, 0), tol = 1e-6)
})

test_that("S10: rows of different widths on one right edge are right-aligned", {
  # right edge 160: right inset 200 - 160 = 40
  tx <- s10_body(s10_text(c(100, 40), c(60, 120)))
  expect_equal(tx$align, "right")
  expect_near(tx$insets[c(1, 3)], c(0, 40), tol = 1e-6)
})

test_that("S10: rows of equal width (within 1 px) are unchanged: centred", {
  expect_equal(s10_body(s10_text(c(60, 60), c(80, 80)))$align, "center")
  expect_equal(s10_body(s10_text(c(60, 60), c(80, 80.5)))$align, "center")
})

test_that("S10: rows that share neither edge are placed as before: centred", {
  # centres both 100; left edges 70 and 50, right edges 130 and 150
  tx <- s10_body(s10_text(c(70, 50), c(60, 100)))
  expect_equal(tx$align, "center")
  expect_equal(tx$insets, c(0, 0, 0, 0))
})

test_that("S10: a one-row text is placed as before", {
  items <- generic_items(list(prim_rect(0, 0, 200, 100),
                              prim_text("alone", x = 70, y = 40, w = 60, h = 20)))
  expect_equal(items$text[[1]]$align, "center")
})

# -- S12. The root group is as large as it says ------------------------------------
#
# Interface readings: the frame is the first shape or group child of the root
# `wpg:wgp`; ids: wp:docPr takes start_id, the frame the next id, so one rect
# plus the frame with start_id 10 gives ids 10, 11 (frame), 12 and next_id 13.

s12_frame <- function(doc) xfirst(root_group(doc), "./wps:wsp | ./wpg:grpSp")

s12_check <- function(doc, info = NULL) {
  root <- root_group(doc)
  f <- s12_frame(doc)
  expect_equal(shape_name(f), "mermaid:frame", info = info)
  gx <- shape_xfrm(root)
  fx <- shape_xfrm(f)
  expect_equal(c(fx$x, fx$y, fx$cx, fx$cy), c(gx$chx, gx$chy, gx$chcx, gx$chcy), info = info)
  expect_equal(shape_prst(f), "rect", info = info)
  expect_equal(shape_fill(f)$kind, "none", info = info)
  expect_equal(shape_ln(f)$kind, "none", info = info)
  expect_length(xfind(f, ".//w:txbxContent"), 0L)
  expect_false(is_missing_node(xfirst(f, "./wps:bodyPr")), info = info)
}

test_that("S12: the root group's first child is an invisible frame over chOff / chExt", {
  doc <- generic_doc(list(prim_rect(20, 20, 100, 40), prim_text("Hi", x = 50, y = 30, w = 40, h = 20)))
  s12_check(doc)
  expect_equal(count_named(doc, "mermaid:frame"), 1L)
})

test_that("S12: it holds at several page scales", {
  for (sc in c(1, 0.5, 0.3)) {
    doc <- generic_doc(list(prim_rect(20, 20, 100, 40)), max_scale = sc)
    s12_check(doc, info = as.character(sc))
  }
})

test_that("S12: it holds when the content does not start at the viewBox corner", {
  doc <- generic_doc(list(prim_rect(100, 60, 50, 30)), viewBox = c(50, 40, 200, 100))
  s12_check(doc)
  doc2 <- generic_doc(list(prim_rect(100, 60, 50, 30)), viewBox = c(-20, -30, 300, 150), max_scale = 0.5)
  s12_check(doc2)
})

test_that("S12: nested groups get no frame, and the frame comes before everything else", {
  doc <- generic_doc(c(in_g(list(prim_rect(20, 20, 40, 30), prim_rect(70, 20, 40, 30)), n = 3, cls = "pair"),
                       list(prim_rect(20, 70, 100, 20))))
  expect_gt(length(xfind(doc, "//wpg:grpSp")), 0L)
  expect_equal(count_named(doc, "mermaid:frame"), 1L)
  kids <- xml2::xml_children(root_group(doc))
  names <- purrr::map_chr(as.list(kids), xml2::xml_name)
  first_shape <- kids[match(TRUE, names %in% c("wsp", "grpSp"))]
  expect_equal(shape_name(first_shape[[1]]), "mermaid:frame")
})

test_that("S12: the frame takes a shape id, counted in next_id; the scene has no row for it", {
  r <- generic_render(list(prim_rect(20, 20, 100, 40)))
  res <- build_diagram_xml(r, start_id = 10L)
  doc <- dml_doc(res$xml)
  ids <- all_ids(doc)
  expect_equal(ids, c(10L, 11L, 12L))
  expect_equal(as.integer(xattr(xfirst(s12_frame(doc), "./wps:cNvPr"), "id")), 11L)
  expect_equal(res$next_id, 13L)
  expect_false(any(grepl("frame", build_scene(r)$items$name)))
  expect_equal(nrow(build_scene(r)$items), 1L)
})

# -- S13. A cylinder's label sits where Mermaid put it ---------------------------------
#
# Box 20..120 x 20..100 (w 100, h 80); the label 40 x 16 at x 50, top `ty`.
# can with a cap of ry 5: adj = round(200000 * 5 / min(100, 80)) = 12500,
# y1 = 80 * 12500 / 200000 = 5, text rectangle offsets (top, bottom) = (10, 5).
#   centre  ty 52: t 32, b 32: net = (32-10) - (32-5) = -5: insets t 0, b 5
#   top     ty 34: t 14: tIns 4;  ty 24: t 4: tIns max(0, 4-10) = 0
#   bottom  ty 70: b 100-86 = 14: bIns 14 - 5 = 9
# can with no cap (default adj 25000): y1 = 80 * 25000 / 200000 = 10, offsets
# (20, 10); centre: net = (32-20) - (32-10) = -10: b 10.
# flowChartMagneticDisk: offsets (80/3, 80/6) = (26.667, 13.333)
#   centre  ty 52: net = (32-26.667) - (32-13.333) = -13.333: b 13.333
#   top     ty 48: t 28: tIns 1.333
#   bottom  ty 70: b 14: bIns 0.667

can_cap <- function() {
  prim_path(paste("M20,25 a50,5 0 0,0 100,0 a50,5 0 0,0 -100,0 l0,70",
                  "a50,5 0 0,0 100,0 l0,-70"), bbox = c(20, 20, 100, 80))
}
plain_box <- function() prim_path("M20,20 L120,20 L120,100 L20,100 Z")

s13_render <- function(shape, prim, ty) {
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  prim$anc <- anc
  txt <- prim_text("Label", x = 50, y = ty, w = 40, h = 16, anc = anc_label(anc))
  mini_render(list(prim, txt), viewBox = c(0, 0, 140, 120),
              db = mini_db(list(db_node("X", shape = shape, dom_id = dom, label = "Label"))))
}
s13_insets <- function(shape, prim, ty) {
  items <- build_scene(s13_render(shape, prim, ty))$items
  expect_equal(items$prst[items$kind == "shape"][[1]], if (shape %in% c("lin-cyl", "disk", "lined-cylinder")) "flowChartMagneticDisk" else "can")
  items$text[has_text(items)][[1]]$insets
}

test_that("S13: can with a cap: vertical insets are measured from the text rectangle", {
  for (s in c("cyl", "cylinder", "db", "database")) {
    expect_near(s13_insets(s, can_cap(), 52)[c(2, 4)], c(0, 5), tol = 0.01, info = s)
    expect_near(s13_insets(s, can_cap(), 34)[c(2, 4)], c(4, 0), tol = 0.01, info = s)
    expect_near(s13_insets(s, can_cap(), 24)[c(2, 4)], c(0, 0), tol = 0.01, info = s)
    expect_near(s13_insets(s, can_cap(), 70)[c(2, 4)], c(0, 9), tol = 0.01, info = s)
  }
})

test_that("S13: can's adj is written from the drawn cap's ry (5 on a short side of 80: 12500)", {
  items <- build_scene(s13_render("cylinder", can_cap(), 52))$items
  expect_equal(unname(items$adj[[which(items$kind == "shape")[[1]]]]["adj"]), 12500)
  doc <- dml_doc(build_diagram_xml(s13_render("cylinder", can_cap(), 52))$xml)
  expect_equal(unname(shape_adj(shape_named(doc, node_name("X")))["adj"]), 12500)
})

test_that("S13: the top and bottom insets reach the XML in EMU", {
  doc <- dml_doc(build_diagram_xml(s13_render("cylinder", can_cap(), 34))$xml)
  bp <- body_pr(shape_named(doc, node_name("X")))
  expect_equal(as.numeric(bp[["tIns"]]), 4 * 9525, tolerance = 0.01)
  expect_true(as.numeric(bp[["bIns"]]) == 0)
})

test_that("S13: can with no cap keeps the default adj and its offsets", {
  items <- build_scene(s13_render("cylinder", plain_box(), 52))$items
  expect_equal(length(items$adj[[which(items$kind == "shape")[[1]]]]), 0L)
  expect_near(items$text[has_text(items)][[1]]$insets[c(2, 4)], c(0, 10), tol = 0.01)
})

test_that("S13: flowChartMagneticDisk: offsets h/3 and h/6", {
  for (s in c("lin-cyl", "disk")) {
    expect_near(s13_insets(s, plain_box(), 52)[c(2, 4)], c(0, 40 / 3), tol = 0.01, info = s)
    expect_near(s13_insets(s, plain_box(), 48)[c(2, 4)], c(4 / 3, 0), tol = 0.01, info = s)
    expect_near(s13_insets(s, plain_box(), 70)[c(2, 4)], c(0, 2 / 3), tol = 0.01, info = s)
  }
})

# -- S6 amendment: loops inside one sub-path ----------------------------------------
#
# Interface readings: a path's bounding box is taken over all the a:pt of its
# moveTo, lnTo and cubicBezTo children (controls included, so the cylinder's
# arcs must be cut at their extremes for the ellipse's box to come out
# exact), in px relative to the item's own box (path units scaled by ext /
# path w; page scale 1). "Closed" is an a:close child.
#
# Subroutine polygon, inner rectangle 30..130 x 20..60 (w 100, h 40), then the
# outer one 8 px wider on each side, one M..Z path of ten points; the item's
# box is 22..138 x 20..60, so relative to it the inner loop's box is
# (8, 0, 100, 40) and the outer's (0, 0, 116, 40).
sub_d <- paste("M30,20 L130,20 L130,60 L30,60 L30,20 L22,20 L138,20 L138,60 L22,60 L22,20 Z")
# Cylinder, w 100, rx 50, ry 5, h 40, top ellipse at y 30 (25..35): item box
# 20..120 x 25..75; the ellipse's box relative to it is (0, 0, 100, 10).
cyl_d <- paste("M20,30 a50,5 0 0,0 100,0 a50,5 0 0,0 -100,0 l0,40 a50,5 0 0,0 100,0 l0,-40")

s6b_wsp <- function(d, rule = NULL, fill = "#ECECFF", bbox = NULL) {
  p <- prim_path(d, bbox = bbox, fill = fill, stroke = if (is.null(fill)) "#9370DB" else NULL)
  if (!is.null(rule)) p <- with_rule(p, rule)
  the_wsp(generic_doc(list(p)))
}
s6b_bbox <- function(path, wsp) {
  k <- (xfind(wsp, "./wps:spPr/a:xfrm/a:ext") |> xnum("cx")) / 9525 / xnum(path, "w")
  pts <- xfind(path, "./a:moveTo/a:pt | ./a:lnTo/a:pt | ./a:cubicBezTo/a:pt")
  x <- xnum(pts, "x") * k
  y <- xnum(pts, "y") * k
  c(min(x), min(y), max(x) - min(x), max(y) - min(y))
}
s6b_closed <- function(path) length(xfind(path, "./a:close")) >= 1L
s6b_n <- function(d, rule = NULL, fill = "#ECECFF", bbox = NULL) {
  length(custgeom_paths(s6b_wsp(d, rule, fill, bbox)))
}
cyl_box <- c(20, 25, 100, 50)

test_that("S6b: the subroutine polygon (one M..Z, ten points) is two closed a:paths, inner then outer", {
  w <- s6b_wsp(sub_d)
  paths <- custgeom_paths(w)
  expect_length(paths, 2L)
  expect_true(all(purrr::map_lgl(as.list(paths), s6b_closed)))
  expect_near(s6b_bbox(paths[[1]], w), c(8, 0, 100, 40), tol = 0.01)
  expect_near(s6b_bbox(paths[[2]], w), c(0, 0, 116, 40), tol = 0.01)
})

test_that("S6b: the same ten points as a polygon prim are two a:paths too", {
  pts <- list(c(30, 20), c(130, 20), c(130, 60), c(30, 60), c(30, 20), c(22, 20), c(138, 20),
              c(138, 60), c(22, 60), c(22, 20))
  w <- the_wsp(generic_doc(list(prim_poly(pts, fill = "#ECECFF", stroke = NULL))))
  expect_length(custgeom_paths(w), 2L)
})

test_that("S6b: the cylinder path (top ellipse, then body) is two a:paths, one the ellipse", {
  w <- s6b_wsp(cyl_d, bbox = cyl_box)
  paths <- custgeom_paths(w)
  expect_length(paths, 2L)
  boxes <- purrr::map(as.list(paths), s6b_bbox, wsp = w)
  hit <- purrr::map_lgl(boxes, function(b) all(abs(b - c(0, 0, 100, 10)) <= 0.01))
  expect_equal(sum(hit), 1L, info = paste(purrr::map_chr(boxes, paste, collapse = " "), collapse = " | "))
  # The ellipse came back to its start: closed. The body ends at the far end
  # of the cap, and the source did not close it: Word strokes an a:close, so
  # one there would draw a chord across the cap. The fill closes it unseen.
  closed <- purrr::map_lgl(as.list(paths), s6b_closed)
  expect_equal(closed, hit)
})

test_that("S6b: the same cylinder closed in the source (Z) has both a:paths closed", {
  w <- s6b_wsp(paste(cyl_d, "Z"), bbox = cyl_box)
  paths <- custgeom_paths(w)
  expect_length(paths, 2L)
  expect_true(all(purrr::map_lgl(as.list(paths), s6b_closed)))
})

test_that("S6b: an open filled outline that never revisits a vertex gets no a:close", {
  # an open five-point "U" (not a rectangle, which would be a preset): Word
  # fills it across its mouth and strokes only the four sides it has
  w <- s6b_wsp("M20,20 L20,60 L50,70 L80,60 L80,20", bbox = c(20, 20, 60, 50))
  paths <- custgeom_paths(w)
  expect_length(paths, 1L)
  expect_false(s6b_closed(paths[[1]]))
})

test_that("S6b: evenodd, or no fill, keeps the one a:path", {
  for (d in c(sub_d, cyl_d)) {
    bb <- if (d == cyl_d) cyl_box else NULL
    expect_equal(s6b_n(d, "evenodd", bbox = bb), 1L)
    expect_equal(s6b_n(d, fill = NULL, bbox = bb), 1L)
  }
})

test_that("S6b: a plain rectangle, and a sub-path that never revisits a vertex, are one a:path", {
  expect_equal(s6b_n("M30,20 L130,20 L80,60 Z"), 1L)
  expect_equal(s6b_n("M30,20 L130,20 L130,60 L30,60 L30.5,20.3 L80,20 Z"), 1L)
})

test_that("S6b: a loop wound the other way inside one sub-path (a real hole) stays one a:path", {
  # outer clockwise (shoelace > 0); the inner leaves and rejoins the top edge
  # at (50, 20): (50,20) (40,30) (60,30) is anticlockwise
  expect_equal(s6b_n("M20,20 L50,20 L40,30 L60,30 L50,20 L80,20 L80,60 L20,60 Z"), 1L)
  # the same inner loop wound the same way is its own a:path
  expect_equal(s6b_n("M20,20 L50,20 L60,30 L40,30 L50,20 L80,20 L80,60 L20,60 Z"), 2L)
})

test_that("S6b: a revisit within 0.005 px counts, one at 0.5 px does not", {
  tail <- "L22,10 L138,10 L138,70 L22,70 Z"
  expect_equal(s6b_n(paste("M30,20 L130,20 L130,60 L30,60 L30.004,20", tail)), 2L)
  expect_equal(s6b_n(paste("M30,20 L130,20 L130,60 L30,60 L30.5,20", tail)), 1L)
})

test_that("S6b: an out-and-back spur (a loop of no area) is not split off", {
  expect_equal(s6b_n("M20,20 L80,20 L80,60 L20,60 L20,20 L10,20 L20,20 Z"), 1L)
  expect_equal(s6b_n("M20,20 L80,20 L90,20 L80,20 L80,60 L20,60 Z"), 1L)
})

test_that("S6b: a registered subroutine whose label does not fit, drawn from the polygon, has two a:paths", {
  # box 22..138 x 20..60 (w 116): text rectangle 0.75 * 116 = 87; a 100 px
  # label needs 104: does not fit, fits the box
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  p <- prim_path(sub_d, fill = "#ECECFF", stroke = "#9370DB", anc = anc)
  txt <- prim_text("Label", x = 30, y = 32, w = 100, h = 16, anc = anc_label(anc))
  r <- mini_render(list(p, txt), viewBox = c(0, 0, 200, 100),
                   db = mini_db(list(db_node("X", shape = "subroutine", dom_id = dom, label = "Label"))))
  node <- shape_named(dml_doc(build_diagram_xml(r)$xml), node_name("X"))
  expect_true(shape_is_custom(node))
  expect_length(custgeom_paths(node), 2L)
})
