# Lines and paint as Mermaid drew them (rules L1 to L8 of contract-lines.md):
# dashes in Mermaid's own lengths (custDash) and line caps, line joins, a
# middle stop for two-stop linear gradients, the dependency arrowhead as a
# stealth head, text as wide as Mermaid's at any scale (nearest half point and
# character spacing for the rest), hand-drawn hatching that follows its
# density, composited HTML backgrounds, and see-through gradients written as
# solid colours moving beneath their siblings. L1's `cap`, L2's `join` and
# `miter_limit` and L7's inline backgrounds in the bridge are in
# tests/node/bridge-lines-paint.test.mjs.
#
# Interface readings (the spec leaves them open; the tests assume these):
#  - A hand-built prim carries `cap` ("butt" | "round" | "square"), `join`
#    ("miter" | "round" | "bevel") and `miter_limit` (a number) as fields of the
#    prim, beside `dash` and `stroke_w` (prim_shape() has no arguments for
#    them, so the tests set the fields on the prim).
#  - Scene items hold `cap`, `join` (chr) and `miter_limit` (dbl) columns, and
#    `fill_bg` (chr, NA for none).
#  - "Written width" W is read off nothing: the expected numbers are worked
#    from the line widths the tests choose (1.5 px = 1.125 pt, 2 px = 1.5 pt,
#    a 1 px line at scale 0.31 lifted to the 0.75 pt floor), so no test needs
#    the rounded EMU width.
#  - L5's row width is the row box's width (`row_boxes`, scene) / the row's
#    bbox (prim): a row of the hand-built text prim is as wide as the prim.
#  - L5's "box not known" is a row prim with no `bbox`.
#  - L6's "median distance between neighbouring hachure lines" is measured
#    across the lines (perpendicular to them); hand-built hachure lines are
#    that far apart exactly.

# -- Helpers ------------------------------------------------------------------------

# A horizontal line 100 px long with `dash`, the stroke width in px and the
# cap / join the prim reports (NULL: the prim says nothing).
line_prim <- function(dash = NULL, stroke_w = 1.5, cap = NULL, join = NULL,
                      miter_limit = NULL, ...) {
  p <- prim_line(10, 50, 110, 50, stroke = "#333333", stroke_w = stroke_w, dash = dash, ...)
  if (!is.null(cap)) p$cap <- cap
  if (!is.null(join)) p$join <- join
  if (!is.null(miter_limit)) p$miter_limit <- miter_limit
  p
}

# The a:ln of the one shape of a drawing of `prim` (page scale 1 unless
# `max_scale` is given).
ln_of <- function(prim, ...) ln_node(the_wsp(generic_doc(list(prim), ...)))

dash_of <- function(..., doc_args = list()) {
  ln <- rlang::exec(ln_of, line_prim(...), !!!doc_args)
  list(ds = ln_custdash(ln), cap = ln_cap(ln),
       prst = !is_missing_node(xfirst(ln, "./a:prstDash")),
       has_cust = !is_missing_node(xfirst(ln, "./a:custDash")))
}

# -- L1. Dashes are Mermaid's own lengths -------------------------------------------------

test_that("L1: every item has a cap column, 'butt' when the prim gives none", {
  items <- generic_items(list(line_prim(dash = c(3, 3)), prim_rect(10, 10, 50, 20)))
  expect_true("cap" %in% names(items))
  expect_type(items$cap, "character")
  expect_equal(items$cap, c("butt", "butt"))
})

test_that("L1: the prim's cap reaches the item; dash stays the array in root px", {
  items <- generic_items(list(line_prim(dash = c(8, 8), cap = "round")))
  expect_equal(items$cap, "round")
  expect_equal(unlist(items$dash[[1]]), c(8, 8))
  expect_equal(generic_items(list(line_prim(cap = "square")))$cap, "square")
})

test_that("L1 worked example: 3,3 px on a 1.5 px line at scale 1, butt, is d = sp = 200000", {
  # W = w = 1.5 * 0.75 = 1.125 pt; dash 3 * 0.75 = 2.25 pt; 2.25 / 1.125 = 2
  r <- dash_of(dash = c(3, 3), stroke_w = 1.5, cap = "butt")
  expect_false(r$prst)
  expect_equal(r$ds$d, 200000)
  expect_equal(r$ds$sp, 200000)
  expect_true(is.na(r$cap))
  # a prim that gives no cap is butt
  r0 <- dash_of(dash = c(3, 3), stroke_w = 1.5)
  expect_equal(r0$ds$d, 200000)
  expect_true(is.na(r0$cap))
})

test_that("L1 worked example: 7,7 px on a 1 px line at scale 0.31 is d = sp = 217000", {
  # floor 0.75 pt: W = 0.75 (the plain width, 1 * 0.75 * 0.31 = 0.2325, is lifted);
  # dash = 7 * 0.75 * 0.31 = 1.6275 pt; 1.6275 / 0.75 = 2.17
  r <- dash_of(dash = c(7, 7), stroke_w = 1, cap = "butt", doc_args = list(max_scale = 0.31, min_stroke_pt = 0.75))
  expect_false(r$prst)
  expect_equal(r$ds$d, 217000)
  expect_equal(r$ds$sp, 217000)
})

test_that("L1 worked example: 8,8 round on a 2 px line at scale 1 is d = 500000, sp = 300000", {
  # w = W = 1.5 pt; dash 6 pt: d = (6 + 1.5) / 1.5, sp = (6 - 1.5) / 1.5
  r <- dash_of(dash = c(8, 8), stroke_w = 2, cap = "round")
  expect_equal(r$ds$d, 500000)
  expect_equal(r$ds$sp, 300000)
  expect_equal(r$cap, "rnd")
  expect_false(r$prst)
})

test_that("L1: a round cap on a lifted line uses the plain width w, not the written width W", {
  # 1 px at scale 0.31, floor 0.75: w = 0.2325, W = 0.75; dash 7,7 = 1.6275 pt
  # d = (1.6275 + 0.2325) / 0.75 = 2.48, sp = (1.6275 - 0.2325) / 0.75 = 1.86
  r <- dash_of(dash = c(7, 7), stroke_w = 1, cap = "round",
               doc_args = list(max_scale = 0.31, min_stroke_pt = 0.75))
  expect_equal(r$ds$d, 248000)
  expect_equal(r$ds$sp, 186000)
})

test_that("L1: a square cap dashes like a butt cap, and writes cap='sq'", {
  r <- dash_of(dash = c(3, 3), stroke_w = 1.5, cap = "square")
  expect_equal(r$ds$d, 200000)
  expect_equal(r$ds$sp, 200000)
  expect_equal(r$cap, "sq")
})

test_that("L1: cap is written on every stroked item with that cap, dashed or not; none for butt", {
  expect_equal(ln_cap(ln_of(line_prim(cap = "round"))), "rnd")
  expect_equal(ln_cap(ln_of(line_prim(cap = "square"))), "sq")
  expect_true(is.na(ln_cap(ln_of(line_prim(cap = "butt")))))
  expect_true(is.na(ln_cap(ln_of(line_prim()))))
  # a shape's outline too
  rect <- prim_rect(10, 10, 80, 30, stroke_w = 2)
  rect$cap <- "round"
  expect_equal(ln_cap(ln_node(the_wsp(generic_doc(list(rect))))), "rnd")
})

test_that("L1: the dash array is one a:ds per (dash, gap) pair; a:prstDash is not written", {
  # 5,3,2 is odd: taken twice over it is 5,3,2,5,3,2 = pairs (5,3), (2,5), (3,2);
  # W = 1.125 pt; px * 0.75 / 1.125 * 100000: 5 -> 333333, 3 -> 200000, 2 -> 133333
  r <- dash_of(dash = c(5, 3, 2), stroke_w = 1.5)
  expect_false(r$prst)
  expect_equal(r$ds$d, c(333333, 133333, 200000))
  expect_equal(r$ds$sp, c(200000, 333333, 133333))
  # a two-pair array
  r2 <- dash_of(dash = c(3, 3, 6, 3), stroke_w = 1.5)
  expect_equal(r2$ds$d, c(200000, 400000))
  expect_equal(r2$ds$sp, c(200000, 200000))
  # a one-number array is one pair, the number twice
  r1 <- dash_of(dash = 3, stroke_w = 1.5)
  expect_equal(r1$ds$d, 200000)
  expect_equal(r1$ds$sp, 200000)
})

test_that("L1: a line with no dash, or no positive entry, is solid: no dash element at all", {
  for (d in list(NULL, c(0, 0), 0)) {
    r <- dash_of(dash = d, stroke_w = 1.5)
    expect_false(r$prst, info = deparse(d))
    expect_false(r$has_cust, info = deparse(d))
  }
})

test_that("L1: every d and sp is at least 1000", {
  # butt: a dash of 0.01 px = 0.0075 pt: 0.0075 / 1.125 * 100000 = 666.7 -> 1000;
  # the gap 4 px = 3 pt: 266667
  r <- dash_of(dash = c(0.01, 4), stroke_w = 1.5)
  expect_equal(r$ds$d, 1000)
  expect_equal(r$ds$sp, 266667)
  # round, 1.5 px (w = W = 1.125 pt): gap 1.5075 px = 1.130625 pt, minus w = 0.005625 pt
  # = 500 -> 1000; dash 3 px: (2.25 + 1.125) / 1.125 = 300000
  r2 <- dash_of(dash = c(3, 1.5075), stroke_w = 1.5, cap = "round")
  expect_equal(r2$ds$d, 300000)
  expect_equal(r2$ds$sp, 1000)
})

test_that("L1: a round cap that closes a gap writes the line solid, but keeps cap='rnd'", {
  # 2 px: w = 1.5 pt. Gap 1 px = 0.75 pt: sp = (0.75 - 1.5) / 1.5 < 0. Gap 2 px = 1.5 pt: sp = 0
  for (gap in c(1, 2)) {
    r <- dash_of(dash = c(8, gap), stroke_w = 2, cap = "round")
    expect_false(r$has_cust, info = as.character(gap))
    expect_false(r$prst, info = as.character(gap))
    expect_equal(r$cap, "rnd", info = as.character(gap))
  }
  # if ANY sp is not above 0 the line is solid: pairs (8,8) and (8,2)
  r <- dash_of(dash = c(8, 8, 8, 2), stroke_w = 2, cap = "round")
  expect_false(r$has_cust)
  # a gap just wider than the cap keeps the dashes: 2.5 px = 1.875 pt: sp = 0.375 / 1.5
  r2 <- dash_of(dash = c(8, 2.5), stroke_w = 2, cap = "round")
  expect_equal(r2$ds$sp, 25000)
  expect_equal(r2$ds$d, 500000)
})

test_that("L1: the dash lengths follow the page scale (at 0.5, lines not lifted)", {
  # 4 px at 0.5 = 1.5 pt written (above the floor, f = 1); 6,4 px = 4.5 / 3 pt:
  # d = 6 * 0.75 * 0.5 / 1.5 = 1.5, sp = 4 * 0.75 * 0.5 / 1.5 = 1
  r <- dash_of(dash = c(6, 4), stroke_w = 4, doc_args = list(max_scale = 0.5, min_stroke_pt = 0.75))
  expect_equal(r$ds$d, 150000)
  expect_equal(r$ds$sp, 100000)
})

test_that("L1: the a:ln children are in schema order with a custom dash", {
  doc <- generic_doc(list(line_prim(dash = c(3, 3), cap = "round", join = "bevel",
                                    marker_end = "flowchart-v2-pointEnd")))
  expect_length(schema_order_problems(doc), 0L)
})

# -- L2. Corners keep their join -------------------------------------------------------------

test_that("L2: every item has join and miter_limit, 'miter' and 4 when the prim gives none", {
  items <- generic_items(list(line_prim(), prim_rect(10, 10, 50, 20)))
  expect_true(all(c("join", "miter_limit") %in% names(items)))
  expect_type(items$join, "character")
  expect_type(items$miter_limit, "double")
  expect_equal(items$join, c("miter", "miter"))
  expect_equal(items$miter_limit, c(4, 4))
})

test_that("L2: the prim's join and miter limit reach the item", {
  items <- generic_items(list(line_prim(join = "bevel"),
                              prim_rect(10, 10, 50, 20, stroke_w = 2)))
  expect_equal(items$join[[1]], "bevel")
  p <- prim_rect(10, 10, 50, 20, stroke_w = 2)
  p$join <- "miter"
  p$miter_limit <- 2.5
  it <- generic_items(list(p))
  expect_equal(it$join, "miter")
  expect_equal(it$miter_limit, 2.5)
})

test_that("L2: a line writes its join: miter with lim = round(limit * 100000), round, or bevel", {
  expect_equal(ln_join(ln_of(line_prim())), list(kind = "miter", lim = 400000))
  expect_equal(ln_join(ln_of(line_prim(join = "miter", miter_limit = 2.5))),
               list(kind = "miter", lim = 250000))
  expect_equal(ln_join(ln_of(line_prim(join = "miter", miter_limit = 1.7))),
               list(kind = "miter", lim = 170000))
  expect_equal(ln_join(ln_of(line_prim(join = "round")))$kind, "round")
  expect_equal(ln_join(ln_of(line_prim(join = "bevel")))$kind, "bevel")
  # only one join element
  expect_length(xfind(ln_of(line_prim(join = "round")), "./a:miter | ./a:round | ./a:bevel"), 1L)
})

test_that("L2: a shape's outline carries its join too", {
  p <- prim_rect(10, 10, 80, 30, stroke_w = 4)
  doc <- generic_doc(list(p))
  expect_equal(ln_join(ln_node(the_wsp(doc))), list(kind = "miter", lim = 400000))
})

test_that("L2: the join comes after the dash element and before the line ends", {
  ln <- ln_of(line_prim(dash = c(3, 3), join = "bevel", marker_end = "flowchart-v2-pointEnd"))
  kids <- ln_child_names(ln)
  expect_true(all(c("custDash", "bevel", "tailEnd") %in% kids))
  expect_lt(match("custDash", kids), match("bevel", kids))
  expect_lt(match("bevel", kids), match("tailEnd", kids))
  # a head too
  ln2 <- ln_of(line_prim(join = "round", marker_start = "class-aggregationStart",
                         marker_end = "flowchart-v2-pointEnd"))
  kids2 <- ln_child_names(ln2)
  expect_lt(match("round", kids2), match("headEnd", kids2))
  expect_lt(match("headEnd", kids2), match("tailEnd", kids2))
})

test_that("L2: an a:ln with no line (a:noFill) carries no join", {
  p <- prim_rect(10, 10, 80, 30, stroke = NULL)
  ln <- ln_node(the_wsp(generic_doc(list(p))))
  if (!is_missing_node(ln)) {
    expect_false(is_missing_node(xfirst(ln, "./a:noFill")))
    expect_length(xfind(ln, "./a:miter | ./a:round | ./a:bevel"), 0L)
  }
})

for_each_fixture("L2: every a:ln with a line has exactly one join, in schema order", function(name) {
  doc <- fixture_doc(name)
  for (ln in as.list(xfind(doc, "//a:ln"))) {
    has_line <- is_missing_node(xfirst(ln, "./a:noFill"))
    n_join <- length(xfind(ln, "./a:miter | ./a:round | ./a:bevel"))
    expect_equal(n_join, if (has_line) 1L else 0L)
    expect_length(xfind(ln, "./a:prstDash"), 0L)
  }
  expect_length(schema_order_problems(doc), 0L)
})

# -- L3. A two-stop gradient gets a middle stop ----------------------------------------------

grad_box <- c(20, 10, 100, 50)

two_stop <- function(c1 = "#F00000", c2 = "#0000A0", a1 = 1, a2 = 1, o1 = 0, o2 = 1) {
  linear_grad(c(20, 0), c(120, 0), list(grad_stop(o1, c1, a1), grad_stop(o2, c2, a2)))
}

fill_stops <- function(grad) {
  p <- prim_rect(grad_box[1], grad_box[2], grad_box[3], grad_box[4], fill_grad = grad)
  grad_of(shape_sppr(the_wsp(generic_doc(list(p)))))
}

test_that("L3: a two-stop linear fill gets a third stop at the mean position, mean colour", {
  # F00000 and 0000A0: (240 + 0) / 2 = 120 = 78, 0, (0 + 160) / 2 = 80 = 50
  g <- fill_stops(two_stop())
  expect_equal(g$stops$color, c("F00000", "780050", "0000A0"))
  expect_equal(g$stops$pos, c(0, 50000, 100000))
  expect_true(all(is.na(g$stops$alpha)))
})

test_that("L3: the middle stop's position is the mean of the two written positions", {
  # offsets 0.2 and 0.9 along a vector that spans the box: 20000 and 90000 -> 55000
  g <- fill_stops(two_stop(o1 = 0.2, o2 = 0.9))
  expect_equal(g$stops$pos, c(20000, 55000, 90000))
})

test_that("L3: the mean colour is of the written colours, after W7's blend over white", {
  # F00000 at alpha 0.25: 240 * 0.25 + 255 * 0.75 = 251.25 -> 251 (FB); G, B: 191.25 -> 191 (BF).
  # 0303A1 opaque. Mean: (251 + 3) / 2 = 127 (7F), (191 + 3) / 2 = 97 (61), (191 + 161) / 2 = 176 (B0)
  g <- fill_stops(two_stop(c1 = "#F00000", a1 = 0.25, c2 = "#0303A1"))
  expect_equal(g$stops$color, c("FBBFBF", "7F61B0", "0303A1"))
  expect_true(all(is.na(g$stops$alpha)))
})

test_that("L3: a two-stop line gradient gets the third stop too", {
  p <- prim_path("M20 10 L120 60", fill = NULL, stroke_w = 3,
                 stroke_grad = two_stop())
  ln <- ln_node(the_wsp(generic_doc(list(p))))
  g <- grad_of(ln)
  expect_equal(g$stops$color, c("F00000", "780050", "0000A0"))
  expect_equal(g$stops$pos, c(0, 50000, 100000))
})

test_that("L3: radial gradients and gradients of three or more stops are unchanged", {
  rad <- radial_grad(c(70, 35), 50, list(grad_stop(0, "#F00000"), grad_stop(1, "#0000A0")))
  g <- fill_stops(rad)
  expect_equal(g$stops$color, c("F00000", "0000A0"))
  three <- linear_grad(c(20, 0), c(120, 0), list(grad_stop(0, "#F00000"), grad_stop(0.5, "#00F000"),
                                                  grad_stop(1, "#0000A0")))
  g3 <- fill_stops(three)
  expect_equal(g3$stops$color, c("F00000", "00F000", "0000A0"))
  expect_equal(g3$stops$pos, c(0, 50000, 100000))
})

test_that("L3: the schema order of a gradient with a middle stop is valid", {
  p <- prim_rect(20, 10, 100, 50, fill_grad = two_stop())
  expect_length(schema_order_problems(generic_doc(list(p))), 0L)
})

# -- L4. The dependency arrowhead is a filled barb -----------------------------------------------

test_that("L4: class-dependency ends are stealth heads, in the scene and in the XML", {
  items <- generic_items(list(prim_line(10, 10, 100, 10, marker_end = "class-dependencyEnd",
                                        marker_start = "class-dependencyStart")))
  expect_equal(items$tail, "stealth")
  expect_equal(items$head, "stealth")
  ln <- shape_ln(the_wsp(generic_doc(list(
    prim_line(10, 50, 150, 50, marker_end = "class-dependencyEnd")))))
  expect_equal(ln$tail, "stealth")
})

test_that("L4: any marker id containing 'dependency' is a stealth end", {
  items <- generic_items(list(prim_line(10, 10, 100, 10, marker_end = "my-dependencyEnd")))
  expect_equal(items$tail, "stealth")
})

test_that("L4: other open arrows are unchanged", {
  for (id in c("requirement-requirement_arrowEnd", "my-stickEnd")) {
    expect_equal(generic_items(list(prim_line(10, 10, 100, 10, marker_end = id)))$tail, "arrow",
                 info = id)
  }
})

# -- L5. Text is as wide as Mermaid's at any scale ---------------------------------------------------

# The w:r runs with text of a one-text drawing, as c(sz, spacing) rows.
text_runs_of <- function(doc) {
  rs <- as.list(xfind(doc, "//w:r[w:t]"))
  tibble::tibble(sz = purrr::map_dbl(rs, function(r) xnum(xfirst(r, "./w:rPr/w:sz"), "w:val")),
                 szcs = purrr::map_dbl(rs, function(r) xnum(xfirst(r, "./w:rPr/w:szCs"), "w:val")),
                 sp = purrr::map_dbl(rs, run_char_spacing))
}

# A free text of one run, 40 px wide, written at `size` px.
fit_doc <- function(text = "Hello", size = 11, w = 40, ...) {
  p <- prim_text(text, x = 30, y = 40, w = w, h = 20, size = size, anchor = "start")
  quietly_expected(generic_doc(list(p), ...))
}

test_that("L5: 11 px at scale 0.59 is written 5 pt (nearest), not 4.5 (floor), and spaced to width", {
  # exact = 11 * 1.5 * 0.59 = 9.735 half points; nearest 10 (floor was 9)
  # fit = 40 * 15 * 0.59 * (1 - 10 / 9.735) / 4 = -2.409 twips -> -2
  r <- text_runs_of(fit_doc("Hello", 11, max_scale = 0.59))
  expect_equal(r$sz, 10)
  expect_equal(r$szcs, 10)
  expect_equal(r$sp, -2)
})

test_that("L5: a tie rounds down: 15 px at scale 1 is 22.5 half points, written 22", {
  # fit = 40 * 15 * (1 - 22 / 22.5) / 4 = +3.333 -> 3
  r <- text_runs_of(fit_doc("Hello", 15))
  expect_equal(r$sz, 22)
  expect_equal(r$sp, 3)
})

test_that("L5: above the tie rounds up: 14.5 px is 21.75 half points, written 22 (floor was 21)", {
  # fit = 40 * 15 * (1 - 22 / 21.75) / 4 = -1.724 -> -2
  r <- text_runs_of(fit_doc("Hello", 14.5))
  expect_equal(r$sz, 22)
  expect_equal(r$sp, -2)
})

test_that("L5: a size that is a whole half point has no spacing and nothing changes", {
  # 16 px at scale 1 = 24 half points; 16 px at scale 0.75 = 18
  r <- text_runs_of(fit_doc("Hello", 16))
  expect_equal(r$sz, 24)
  expect_true(is.na(r$sp))
  r2 <- text_runs_of(fit_doc("Hello", 16, max_scale = 0.75))
  expect_equal(r2$sz, 18)
  expect_true(is.na(r2$sp))
})

test_that("L5: font_scale is part of the exact size and of the width", {
  # exact = 11 * 1.5 * 1 * 1.25 = 20.625; nearest 21
  # fit = 40 * 15 * 1.25 * (1 - 21 / 20.625) / 4 = -3.409 -> -3
  r <- text_runs_of(fit_doc("Hello", 11, font_scale = 1.25))
  expect_equal(r$sz, 21)
  expect_equal(r$sp, -3)
})

test_that("L5: a one-character row has no spacing (no gaps)", {
  r <- text_runs_of(fit_doc("W", 11, w = 8, max_scale = 0.59))
  expect_equal(r$sz, 10)
  expect_true(is.na(r$sp))
})

test_that("L5: a row whose box is not known gets no spacing", {
  p <- prim_text("Hello", x = 30, y = 40, w = 40, h = 20, size = 11, anchor = "start")
  p$rows[[1]]$bbox <- NULL
  r <- text_runs_of(quietly_expected(generic_doc(list(p), max_scale = 0.59)))
  expect_equal(r$sz, 10)
  expect_true(is.na(r$sp))
})

test_that("L5: the size is still at least 2 half points", {
  r <- text_runs_of(fit_doc("Hello", 0.4))
  expect_equal(r$sz, 2)
})

test_that("L5: characters are counted over the whole row, each run with its own size", {
  # row 'He' (11 px) + 'llo' (16 px) = 5 characters, 40 px wide, scale 0.59:
  # run 1: exact 9.735, written 10: 40 * 8.85 * (1 - 10 / 9.735) / 4 = -2.409 -> -2
  # run 2: exact 14.16, written 14: 40 * 8.85 * (1 - 14 / 14.16) / 4 = +1.0 -> 1
  # (counted per run, run 1 would be -9.6 and run 2 -1.0 / 2)
  p <- prim_text(rows = list(list(text_run("He", size = 11), text_run("llo", size = 16))),
                 x = 30, y = 40, w = 40, h = 20, anchor = "start")
  r <- text_runs_of(quietly_expected(generic_doc(list(p), max_scale = 0.59)))
  expect_equal(r$sz, c(10, 14))
  expect_equal(r$sp, c(-2, 1))
})

test_that("L5: each row uses its own width and character count", {
  # row 1 'Hello', 40 px: -2.409 -> -2. Row 2 'ab', 20 px, 2 characters:
  # 20 * 8.85 * (1 - 10 / 9.735) / 1 = -4.818 -> -5
  p <- prim_text(c("Hello", "ab"), x = 30, y = 30, w = 40, h = 40, size = 11, anchor = "start")
  p$rows[[2]]$bbox[[3]] <- 20
  r <- text_runs_of(quietly_expected(generic_doc(list(p), max_scale = 0.59)))
  expect_equal(r$sz, c(10, 10))
  expect_equal(r$sp, c(-2, -5))
})

# A centred two-run row 80 px wide in the rect 20..180 (centre 100), size 11.5
# px, 10 characters, with the bridge's X4 spacing `s` px on both runs.
fit_squeezed <- function(s) {
  p <- prim_text(rows = list(list(text_run("<<per", size = 11.5), text_run("son>>", size = 11.5))),
                 x = 60, y = 40, w = 80, h = 20, anchor = "middle")
  p$rows[[1]]$spacing <- s
  quietly_expected(generic_doc(list(prim_rect(20, 20, 160, 60), p),
                               viewBox = c(0, 0, 200, 100)))
}

test_that("L5: with X4's spacing the written value is the rounded SUM of the unrounded twips", {
  # 11.5 px at scale 1: exact 17.25, written 17. The fit is taken from the
  # row's NATURAL width, the 80 px the browser drew less its own spacing over
  # the 9 gaps: 80 + 1.03 * 9 = 89.27; fit = 89.27 * 15 * (1 - 17 / 17.25) / 9
  # = +2.1563 (the squeezed 80 px would give +1.9324).
  # X4: -1.03 px = -15.45 twips. Sum -13.2937 -> -13 (from 80 px: -13.52 -> -14)
  doc <- fit_squeezed(-1.03)
  r <- text_runs_of(doc)
  expect_equal(r$sz, c(17, 17))
  expect_equal(r$sp, c(-13, -13))
})

test_that("L5: X4's indent correction uses the total spacing", {
  # total -13: right indent 13, left 0
  expect_equal(unname(doc_indents(fit_squeezed(-1.03))), rbind(c(0, 13)))
  # +0.6 px = 9 twips (under 10 on its own); natural 80 - 5.4 = 74.6, fit
  # 74.6 * 15 * (1 - 17 / 17.25) / 9 = 1.802; 10.80 -> 11: a centred row, left indent 11
  doc <- fit_squeezed(0.6)
  expect_equal(text_runs_of(doc)$sp, c(11, 11))
  expect_equal(unname(doc_indents(doc)), rbind(c(11, 0)))
})

# -- L6. Hand-drawn hatching follows its density ------------------------------------------------------

# Hachure strokes `gap` px apart (measured across the lines), `sw` px wide, at
# `angle` degrees, over the box x, y, w, h, drawn twice as rough.js does: the
# second stroke `offset` px along the normal from the first. Opens, as
# Mermaid's does, with two strokes of no length at the box's corner.
hachure_dense <- function(x, y, w, h, angle, stroke, gap, sw, offset = 0) {
  a <- angle * pi / 180
  d <- c(cos(a), sin(a))
  nrm <- c(-d[2], d[1])
  corners <- rbind(c(x, y), c(x + w, y), c(x, y + h), c(x + w, y + h))
  offs <- corners %*% nrm
  levels <- seq(min(offs) + gap / 2, max(offs) - gap / 2, by = gap)
  clip <- function(k) {
    p0 <- k * nrm
    lim <- rbind(c(x, x + w), c(y, y + h))
    t <- c(-Inf, Inf)
    for (ax in 1:2) {
      if (abs(d[ax]) < 1e-12) {
        if (p0[ax] < lim[ax, 1] || p0[ax] > lim[ax, 2]) return(NULL)
      } else {
        tt <- sort((lim[ax, ] - p0[ax]) / d[ax])
        t <- c(max(t[1], tt[1]), min(t[2], tt[2]))
      }
    }
    if (t[2] - t[1] < 1) return(NULL)
    rbind(p0 + t[1] * d, p0 + t[2] * d)
  }
  fmt <- function(v) format(round(v, 4), scientific = FALSE, trim = TRUE)
  stroke_d <- function(s) {
    a0 <- s[1, ]; a1 <- s[2, ]
    c1 <- a0 + (a1 - a0) / 3; c2 <- a0 + 2 * (a1 - a0) / 3
    sprintf("M%s %s C%s %s, %s %s, %s %s", fmt(a0[1]), fmt(a0[2]), fmt(c1[1]), fmt(c1[2]),
            fmt(c2[1]), fmt(c2[2]), fmt(a1[1]), fmt(a1[2]))
  }
  dot <- sprintf("M%s %s C%s %s, %s %s, %s %s", fmt(x), fmt(y), fmt(x), fmt(y), fmt(x),
                 fmt(y), fmt(x), fmt(y))
  segs <- purrr::map(levels, function(k) {
    list(clip(k), if (offset != 0) clip(k + offset) else clip(k))
  })
  strokes <- unlist(purrr::map(segs, function(pair) purrr::map_chr(purrr::compact(pair), stroke_d)))
  prim_path(paste(c(dot, dot, strokes), collapse = " "), bbox = c(x, y, w, h), fill = NULL,
            stroke = stroke, stroke_w = sw)
}

# The hand-drawn node A (box 20, 20, 100 x 60) filled with such a hachure.
dense_node <- function(angle = -45, gap = 10, sw = 4, stroke = "#1F1F1F", offset = 0,
                       box = c(20, 20, 100, 60)) {
  handdrawn_node_render(fill_prim = hachure_dense(box[1], box[2], box[3], box[4], angle,
                                                  stroke, gap, sw, offset))
}

dense_item <- function(...) item_named(build_scene(dense_node(...))$items, "mermaid:node:A")

dense_patt <- function(...) {
  patt_of(shape_sppr(shape_named(dml_doc(build_diagram_xml(dense_node(...))$xml), "mermaid:node:A")))
}

test_that("L6: every item has fill_bg, NA for an ordinary fill", {
  items <- generic_items(list(prim_rect(10, 10, 50, 20)))
  expect_true("fill_bg" %in% names(items))
  expect_type(items$fill_bg, "character")
  expect_true(is.na(items$fill_bg))
})

test_that("L6: Mermaid's default (4 px strokes 5.2 px apart: c = 0.77, m = 0.54) is dark on #868686", {
  # c = 4 / 5.2 = 0.7692; m = 2c - 1 = 0.5385; #1F1F1F: 31 * 0.5385 + 255 * 0.4615 = 134.4 -> 134 = 86
  it <- dense_item(gap = 5.2, sw = 4)
  expect_equal(it$fill_pattern, "dkUpDiag")
  expect_equal(it$fill_bg, "868686")
  patt <- dense_patt(gap = 5.2, sw = 4)
  expect_equal(patt$prst, "dkUpDiag")
  expect_equal(patt$fg, "1F1F1F")
  expect_true(patt$has_bg)
  expect_equal(patt$bg, "868686")
  expect_true(is.na(patt$bg_alpha))     # opaque
})

test_that("L6: rough.js's doubled lines (closer than half the stroke) count as one, and widen it", {
  # the second stroke 0.9 px from the first (< 4 / 2): the pitch is still 5.2,
  # and the pair covers 4 + 0.9: c = 4.9 / 5.2 = 0.9423; m = 0.8846;
  # #1F1F1F: 31 * 0.8846 + 255 * 0.1154 = 56.85 -> 57 = 39
  it <- dense_item(gap = 5.2, sw = 4, offset = 0.9)
  expect_equal(it$fill_pattern, "dkUpDiag")
  expect_equal(it$fill_bg, "393939")
  # 4.9 / 10 = 0.49: still the dark pattern with nothing behind it
  it2 <- dense_item(gap = 10, sw = 4, offset = 0.9)
  expect_equal(it2$fill_pattern, "dkUpDiag")
  expect_true(is.na(it2$fill_bg))
})

test_that("L6: c below 0.35 is the light pattern with a transparent background", {
  # 1 px strokes 5 px apart: c = 0.2; 4 px strokes 12 px apart: c = 0.333
  for (cfg in list(c(5, 1), c(12, 4))) {
    it <- dense_item(gap = cfg[[1]], sw = cfg[[2]])
    expect_equal(it$fill_pattern, "ltUpDiag", info = paste(cfg, collapse = "/"))
    expect_true(is.na(it$fill_bg), info = paste(cfg, collapse = "/"))
    patt <- dense_patt(gap = cfg[[1]], sw = cfg[[2]])
    expect_equal(patt$prst, "ltUpDiag")
    expect_true(patt$has_bg && isTRUE(patt$bg_alpha == 0))
  }
})

test_that("L6: 0.35 <= c < 0.5 is the dark pattern with a transparent background", {
  # 4 / 11 = 0.364; 4 / 10 = 0.4; 4 / 8.5 = 0.471
  for (gap in c(11, 10, 8.5)) {
    it <- dense_item(gap = gap, sw = 4)
    expect_equal(it$fill_pattern, "dkUpDiag", info = as.character(gap))
    expect_true(is.na(it$fill_bg), info = as.character(gap))
    patt <- dense_patt(gap = gap, sw = 4)
    expect_equal(patt$prst, "dkUpDiag")
    expect_equal(patt$fg, "1F1F1F")
    expect_true(patt$has_bg && isTRUE(patt$bg_alpha == 0))
  }
})

test_that("L6: c >= 0.5 puts the hachure colour blended over white behind the dark pattern", {
  # 4 / 7.5 = 0.5333, m = 0.0667: 31 * 0.0667 + 255 * 0.9333 = 240.07 -> F0
  expect_equal(dense_item(gap = 7.5, sw = 4)$fill_bg, "F0F0F0")
  # 3 / 5 = 0.6, m = 0.2: 31 * 0.2 + 255 * 0.8 = 210.2 -> D2
  expect_equal(dense_item(gap = 5, sw = 3)$fill_bg, "D2D2D2")
  # c = 1.25 (5 px strokes 4 px apart): m = min(1, 1.5) = 1: the colour itself
  expect_equal(dense_item(gap = 4, sw = 5)$fill_bg, "1F1F1F")
  patt <- dense_patt(gap = 5, sw = 3)
  expect_equal(patt$bg, "D2D2D2")
  expect_true(is.na(patt$bg_alpha))
})

test_that("L6: each channel is blended on its own", {
  # #204080 at m = 0.2 (3 px strokes 5 px apart): 32 * 0.2 + 204 = 210.4 -> D2;
  # 64 * 0.2 + 204 = 216.8 -> D9; 128 * 0.2 + 204 = 229.6 -> E6
  expect_equal(dense_item(gap = 5, sw = 3, stroke = "#204080")$fill_bg, "D2D9E6")
})

test_that("L6: the dark pattern follows the direction of the strokes", {
  # c = 0.4 (dark, transparent) in each direction; the names follow the light ones
  cases <- c("-41" = "dkUpDiag", "-49" = "dkUpDiag", "45" = "dkDnDiag", "0" = "dkHorz",
             "90" = "dkVert")
  for (ang in names(cases)) {
    it <- dense_item(angle = as.numeric(ang), gap = 10, sw = 4)
    expect_equal(it$fill_pattern, cases[[ang]], info = ang)
    expect_true(is.na(it$fill_bg), info = ang)
  }
  # and with a background (c = 0.6)
  expect_equal(dense_item(angle = 45, gap = 5, sw = 3)$fill_pattern, "dkDnDiag")
  expect_equal(dense_item(angle = 90, gap = 5, sw = 3)$fill_pattern, "dkVert")
})

test_that("L6: when the spacing cannot be measured (fewer than two lines) the light pattern stays", {
  # a horizontal hachure over a box 8 px high has one line (doubled): 4 px strokes
  it <- dense_item(angle = 0, gap = 5, sw = 4, offset = 0.9, box = c(20, 20, 100, 8))
  expect_equal(it$fill_pattern, "ltHorz")
  expect_true(is.na(it$fill_bg))
  patt <- dense_patt(angle = 0, gap = 5, sw = 4, box = c(20, 20, 100, 8))
  expect_equal(patt$prst, "ltHorz")
  expect_true(patt$has_bg && isTRUE(patt$bg_alpha == 0))
})

test_that("L6: the schema order of a pattern fill with a background is valid", {
  doc <- dml_doc(build_diagram_xml(dense_node(gap = 5.2, sw = 4))$xml)
  expect_length(schema_order_problems(doc), 0L)
})

# -- L7. Only painted backgrounds are boxes (scene; the bridge half is in tests/node) -------------------

test_that("L7: coinciding HTML boxes composite 'over' in paint order: colour and alpha", {
  bg <- function(col, a) prim_rect(50, 20, 40, 24, fill = col, fill_a = a, stroke = NULL,
                                   tag = "div", html = TRUE)
  # red at 0.5 under blue at 0.5: a = 1 - 0.5 * 0.5 = 0.75;
  # R = 255 * 0.5 * 0.5 / 0.75 = 85 (55), B = 255 * 0.5 / 0.75 = 170 (AA)
  items <- generic_items(list(bg("#FF0000", 0.5), bg("#0000FF", 0.5)))
  expect_equal(nrow(items), 1L)
  expect_equal(items$fill_a, 0.75, tolerance = 1e-6)
  expect_equal(items$fill, "5500AA")
  # the other way round is another colour
  expect_equal(generic_items(list(bg("#0000FF", 0.5), bg("#FF0000", 0.5)))$fill, "AA0055")
})

test_that("L7: three layers: black 0.5, white 0.5, black 0.5 over the page", {
  bg <- function(col, a) prim_rect(50, 20, 40, 24, fill = col, fill_a = a, stroke = NULL,
                                   tag = "div", html = TRUE)
  # black under white: a = 0.75, premultiplied grey 255 * 0.5 = 127.5 -> colour 170;
  # black over that: a = 0.875, premultiplied 170 * 0.75 * 0.5 = 63.75 -> 72.86 -> 73 = 49
  items <- generic_items(list(bg("#000000", 0.5), bg("#FFFFFF", 0.5), bg("#000000", 0.5)))
  expect_equal(nrow(items), 1L)
  expect_equal(items$fill_a, 0.875, tolerance = 1e-6)
  expect_equal(items$fill, "494949")
})

test_that("L7: boxes of one colour composite as before (the same colour, combined alpha)", {
  bg <- function(a) prim_rect(50, 20, 40, 24, fill = "#E8E8E8", fill_a = a, stroke = NULL,
                              tag = "div", html = TRUE)
  items <- generic_items(list(bg(0.5), bg(0.8), bg(0.8)))
  expect_equal(items$fill, "E8E8E8")
  expect_equal(items$fill_a, 0.98, tolerance = 1e-6)
})

# -- L8. A see-through gradient is see-through however it is written --------------------------------------

same_colour_grad <- function(a) {
  linear_grad(c(20, 0), c(120, 0), list(grad_stop(0, "#FF0000", a), grad_stop(1, "#FF0000", a)))
}

three_rects8 <- function(grad_prim) {
  generic_doc(list(prim_rect(10, 10, 60, 30, fill = "#00FF00"), grad_prim,
                   prim_rect(130, 10, 60, 30, fill = "#FFFF00")))
}

test_that("L8: a same-colour gradient with alpha is written solid and moves beneath its siblings", {
  doc <- three_rects8(prim_rect(20, 50, 100, 40, fill_grad = same_colour_grad(0.6)))
  shapes <- as.list(all_wsp(doc))
  expect_length(shapes, 3L)
  f <- shape_fill(shapes[[1]])
  expect_equal(f$kind, "solid")
  expect_equal(f$color, "FF0000")
  expect_equal(f$alpha, 60000)
  expect_equal(shape_fill(shapes[[2]])$color, "00FF00")
  expect_equal(shape_fill(shapes[[3]])$color, "FFFF00")
})

test_that("L8: the same in the scene's paint order", {
  r <- generic_render(list(prim_rect(10, 10, 60, 30, fill = "#00FF00"),
                           prim_rect(20, 50, 100, 40, fill_grad = same_colour_grad(0.6)),
                           prim_rect(130, 10, 60, 30, fill = "#FFFF00")))
  items <- build_scene(r)$items
  expect_equal(items$fill, c("FF0000", "00FF00", "FFFF00"))
})

test_that("L8: a same-colour gradient with no alpha below 1 stays in place", {
  doc <- three_rects8(prim_rect(20, 50, 100, 40, fill_grad = same_colour_grad(1)))
  shapes <- as.list(all_wsp(doc))
  expect_equal(shape_fill(shapes[[1]])$color, "00FF00")
  expect_equal(shape_fill(shapes[[2]])$color, "FF0000")
  expect_equal(shape_fill(shapes[[3]])$color, "FFFF00")
})
