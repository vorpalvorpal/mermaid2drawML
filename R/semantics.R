# R/semantics.R
# The diagram units the bridge reports (nodes, subgraphs, edges and edge
# labels of the diagrams whose Mermaid data has them), what Mermaid's own
# node data says about them, and the flowchart shape registry: which node
# shapes are a Word preset, and how a registered node becomes one shape.
# The generic conversion these build on is in R/scene.R; how units and
# loose items nest and are named is in R/assemble.R; line ends are in
# R/markers.R.

# ---- Word's text rectangles --------------------------------------------------
#
# Word wraps a shape's text at the preset's text rectangle, not at its box.
# Each function below gives, for a preset with adjust values `adj` (named,
# DrawingML units; numeric(0) for the preset's defaults) drawn w x h, its
# text rectangle as c(share, offset, top, bottom): `share`, the rectangle's
# width as a share of w, centred; `offset`, how far (px) the rectangle lies
# inside each side of the box when a text may be inset within it, NA when it
# may not (Word measures insets from the rectangle, which for most narrow
# figures is not where the drawing measured them); `top` and `bottom`, how
# far the rectangle lies below the box's top and above its bottom, NA when
# it runs the box's whole height (a cylinder's does not, and its insets are
# measured from it). share NA: the rectangle is off centre, and no text is
# put in the shape. From the presets' definitions
# (presetShapeDefinitions.xml). The slanted figures' rectangles come out
# about 2 % narrower in Word than their formulas give (.slant_share).

# The adjust value `adj`, or the preset's default.
adj_or <- function(adj, default) if ("adj" %in% names(adj)) adj[["adj"]] else default

text_rect <- function(share, offset, top = NA_real_, bottom = NA_real_) {
  c(share = share, offset = offset, top = top, bottom = bottom)
}
text_rect_full <- function(adj, w, h) text_rect(1, 0)
text_rect_none <- function(adj, w, h) text_rect(NA_real_, NA_real_)
text_rect_fixed <- function(share) function(adj, w, h) text_rect(share, NA_real_)

# A cylinder (can): from twice the cap's depth below the top to the cap's
# depth above the bottom, the cap's depth being y1 = min(w, h) adj / 200000
# (confirmed in Word).
text_rect_can <- function(adj, w, h) {
  y1 <- min(w, h) * adj_or(adj, 25000) / 200000
  text_rect(1, 0, 2 * y1, y1)
}

# A lined cylinder (flowChartMagneticDisk): from a third of the height to a
# sixth above the bottom.
text_rect_disk <- function(adj, w, h) text_rect(1, 0, h / 3, h / 6)

# The corner radius of a roundRect, px.
round_rect_radius <- function(adj, w, h) adj_or(adj, 16667) / 100000 * min(w, h)

text_rect_round <- function(adj, w, h) {
  r <- round_rect_radius(adj, w, h)
  text_rect(1 - 0.586 * r / w, 0.293 * r)
}

.slant_share <- 0.98

text_rect_hexagon <- function(adj, w, h) {
  m <- 50000 * w / min(w, h)
  a <- min(adj_or(adj, 25000), m)
  q <- if (a <= m / 2) 2 + 4 * a / m else 4 + 6 * (a - m / 2) / m
  text_rect(.slant_share * (1 - q / 12), NA_real_)
}

text_rect_parallelogram <- function(adj, w, h) {
  m <- 100000 * w / min(w, h)
  a <- min(adj_or(adj, 25000), m)
  text_rect(.slant_share * (1 - (1 + 5 * a / m) / 6), NA_real_)
}

text_rect_trapezoid <- function(adj, w, h) {
  m <- 50000 * w / min(w, h)
  a <- min(adj_or(adj, 25000), m)
  text_rect(.slant_share * (1 - (2 / 3) * a / m), NA_real_)
}

# ---- the shape registry ------------------------------------------------------

# Flowchart shapes whose Word preset is the same figure, one row per figure
# with every name a node of it can carry in `db$nodes[[i]]$shape`: Mermaid's
# internal names and every `@{ shape: ... }` short name and alias (from the
# shape definitions in mermaid/dist). Shapes Word has no true preset for are
# left out, so they are drawn from their real outline. No figure is flipped
# vertically: Word would turn its text upside down. `text_rect` is the
# figure's text rectangle (above). `fits_only`: Word fixes where the figure's
# inner lines and curves lie, so a label wider than its text rectangle is
# crossed by them; such a node keeps its preset only when its text fits the
# rectangle, and is otherwise drawn from its real outline. Left out because
# the preset is a different or misfitted figure: lightningBolt (mirrored),
# flowChartMagneticDrum (its cap is a third of the width and runs through the
# label) and flowChartMultidocument (its back sheets lie so far out that the
# label meets the front sheet's edge).
.registry_figures <- tibble::tribble(
  ~prst,                         ~flip_h, ~adj,    ~adj_default, ~text_rect,               ~fits_only, ~shapes,
  # rectangles
  "rect",                        FALSE,   "none",  NA,  text_rect_full,          FALSE,  c("squareRect", "rect", "proc", "process", "rectangle", "text",
                                                                                     "fork", "join", "forkJoin"),
  "roundRect",                   FALSE,   "round", NA,  text_rect_round,         FALSE,  c("roundedRect", "rounded", "event"),
  "roundRect",                   FALSE,   "round", 50000, text_rect_round,         FALSE,  c("stadium", "terminal", "pill"),
  "snip1Rect",                   TRUE,    "none",  NA,  text_rect_none,          FALSE,  c("notch-rect", "card", "notched-rectangle"),
  # circles and ellipses
  "ellipse",                     FALSE,   "none",  NA,  text_rect_fixed(0.707),  FALSE,  c("circle", "circ", "ellipse", "sm-circ", "start",
                                                                                     "small-circle", "stateStart", "f-circ", "junction",
                                                                                     "filled-circle"),
  "flowChartSummingJunction",    FALSE,   "none",  NA,  text_rect_fixed(0.707),  FALSE,  c("cross-circ", "summary", "crossed-circle"),
  # polygons; "choice" is the state diagram's choice pseudo-state
  "diamond",                     FALSE,   "none",  NA,  text_rect_fixed(0.5),    FALSE,  c("diamond", "choice", "diam", "decision", "question"),
  "hexagon",                     FALSE,   "hex",   NA,  text_rect_hexagon,       FALSE,  c("hexagon", "hex", "prepare"),
  "parallelogram",               FALSE,   "slant", NA,  text_rect_parallelogram, FALSE,  c("lean_right", "lean-r", "lean-right", "in-out"),
  "parallelogram",               TRUE,    "slant", NA,  text_rect_parallelogram, FALSE,  c("lean_left", "lean-l", "lean-left", "out-in"),
  "trapezoid",                   FALSE,   "slant", NA,  text_rect_trapezoid,     FALSE,  c("trapezoid", "trap-b", "priority", "trapezoid-bottom"),
  "flowChartExtract",            FALSE,   "none",  NA,  text_rect_fixed(0.5),    FALSE,  c("tri", "extract", "triangle"),
  "flowChartMerge",              FALSE,   "none",  NA,  text_rect_fixed(0.5),    FALSE,  c("flip-tri", "manual-file", "flipped-triangle"),
  "flowChartCollate",            FALSE,   "none",  NA,  text_rect_fixed(0.5),    FALSE,  c("hourglass", "collate"),
  "flowChartManualInput",        FALSE,   "none",  NA,  text_rect_full,          FALSE,  c("sl-rect", "manual-input", "sloped-rectangle"),
  # flowchart symbols
  "flowChartPredefinedProcess",  FALSE,   "none",  NA,  text_rect_fixed(0.75),   TRUE,   c("subroutine", "fr-rect", "subprocess", "subproc",
                                                                                     "framed-rectangle"),
  "flowChartDocument",           FALSE,   "none",  NA,  text_rect_full,          FALSE,  c("doc", "document"),
  "flowChartInternalStorage",    FALSE,   "none",  NA,  text_rect_none,          FALSE,  c("win-pane", "internal-storage", "window-pane"),
  "flowChartDelay",              FALSE,   "none",  NA,  text_rect_none,          FALSE,  c("delay", "half-rounded-rectangle"),
  "flowChartDisplay",            FALSE,   "none",  NA,  text_rect_fixed(0.667),  TRUE,   c("curv-trap", "curved-trapezoid", "display"),
  "flowChartOnlineStorage",      FALSE,   "none",  NA,  text_rect_fixed(0.667),  TRUE,   c("bow-rect", "stored-data", "bow-tie-rectangle"),
  "flowChartPunchedTape",        FALSE,   "none",  NA,  text_rect_full,          FALSE,  c("flag", "paper-tape"),
  # cylinders
  "can",                         FALSE,   "cap",   NA,  text_rect_can,           FALSE,  c("cylinder", "cyl", "db", "database"),
  "flowChartMagneticDisk",       FALSE,   "none",  NA,  text_rect_disk,          FALSE,  c("lin-cyl", "disk", "lined-cylinder"),
  # pictures
  "cloud",                       FALSE,   "none",  NA,  text_rect_none,          FALSE,  "cloud"
)

#' The text rectangle c(share, offset, top, bottom) of a figure drawn w x h (see "Word's
#' text rectangles"): custom geometry declares its whole box; a preset the
#' registry does not know has none
#' @noRd
figure_text_rect <- function(prst, adj, w, h) {
  if (is.na(prst)) return(text_rect_full(adj, w, h))
  hit <- match(prst, .registry_figures$prst)
  if (is.na(hit) || !isTRUE(w > 0 && h > 0)) return(text_rect_none(adj, w, h))
  .registry_figures$text_rect[[hit]](adj, w, h)
}

#' The shape registry: one row per shape name
#'
#' Columns: `shape`; `prst`, the Word preset; `flip_h`, `flip_v`; `adj`, how
#' the adjust value is measured from the drawing ("none"; "round": the corner
#' radius; "slant": the horizontal inset of a parallelogram or trapezoid;
#' "hex": the hexagon's inset; "cap": a cylinder's cap depth); `adj_default`,
#' the adjust value when the drawing gives no measure (a stadium is fully
#' rounded however it is drawn), NA for the preset's own default;
#' `fits_only`, TRUE for a figure kept only when the label fits its text
#' rectangle.
#' @noRd
shape_registry <- function() {
  figs <- .registry_figures
  rows <- rep(seq_len(nrow(figs)), lengths(figs$shapes))
  tibble::tibble(shape = unlist(figs$shapes), prst = figs$prst[rows],
                 flip_h = figs$flip_h[rows], flip_v = FALSE, adj = figs$adj[rows],
                 adj_default = figs$adj_default[rows], fits_only = figs$fits_only[rows])
}

# ---- Mermaid's node data --------------------------------------------------------

db_field <- function(xs, name) purrr::map_chr(xs, function(x) json_chr(x[[name]]))

# What the db says about each node and group, by its id (a unit's id).
db_node_table <- function(db) {
  nodes <- db$nodes %||% list()
  quick_tibble(
    id = db_field(nodes, "id"), shape = db_field(nodes, "shape"),
    parent = db_field(nodes, "parentId"), look = db_field(nodes, "look"),
    is_group = purrr::map_lgl(nodes, function(n) isTRUE(n$isGroup))
  )
}

# ---- units -------------------------------------------------------------------
#
# The bridge says which element is which unit: an `anc` entry, or the prim
# itself for an edge path, carries `unit = {kind, id[, start, end]}`, with
# `id` the unit's id in Mermaid's own data. Nothing here guesses a unit from
# classes or DOM ids.

# The unit a piece belongs to: its own (an edge path), else its innermost
# ancestor's. `sig` tells apart neighbouring units, `hand_drawn` is what the
# unit's element says about the look.
piece_unit <- function(i, unit, anc) {
  if (is_unit(unit)) return(unit_fields(unit, sig = paste0("prim#", i), hand_drawn = FALSE))
  k <- purrr::detect_index(anc, function(a) is_unit(a$unit), .dir = "backward")
  if (k == 0L) return(unit_fields(NULL, sig = "", hand_drawn = FALSE))
  a <- anc[[k]]
  # Two elements may draw units of one id (an edge's two labels); the DOM
  # serial keeps them apart.
  sig <- paste(k, a$n %||% "", a$unit$kind, a$unit$id, sep = "\u001f")
  unit_fields(a$unit, sig = sig,
              hand_drawn = "rough-node" %in% class_tokens(a$cls) ||
                identical(a$data$look, "handDrawn"))
}

# The kinds of unit the scene assembles; another kind is drawn as loose items.
.unit_kinds <- c("node", "subgraph", "edge", "edge_label")

is_unit <- function(unit) isTRUE(unit$kind %in% .unit_kinds)

unit_fields <- function(unit, sig, hand_drawn) {
  list(kind = json_chr(unit[["kind"]]), id = json_chr(unit[["id"]]),
       start = json_chr(unit[["start"]]), end = json_chr(unit[["end"]]),
       sig = sig, hand_drawn = hand_drawn)
}

class_tokens <- function(cls) {
  tok <- strsplit(as.character(cls %||% ""), "\\s+")[[1]]
  tok[nzchar(tok)]
}

#' The unit of every piece, as a tibble aligned with `pieces`
#'
#' A unit is a run of consecutive pieces under the same unit element (the
#' DOM keeps an element's descendants together); a prim that is a unit is a
#' unit of its own.
#' @noRd
piece_units <- function(pieces) {
  info <- purrr::pmap(list(pieces$i, pieces$unit, pieces$anc), piece_unit)
  field <- function(name) purrr::map_chr(info, name)
  u <- quick_tibble(kind = field("kind"), id = field("id"), start = field("start"),
                    end = field("end"), sig = field("sig"),
                    hand_drawn = purrr::map_lgl(info, "hand_drawn"))
  n <- nrow(u)
  run <- cumsum(c(TRUE, u$sig[-1L] != u$sig[-n]))[seq_len(n)]
  u$key <- ifelse(is.na(u$kind), NA_character_, paste0("u", run))
  u
}

#' One row per unit: its kind, paint position, id, ends and name, and what
#' the db says about it (nodes and subgraphs, by their id)
#' @noRd
unit_table <- function(pu, pos, nodes) {
  keyed <- !is.na(pu$key)
  first <- !duplicated(pu$key) & keyed
  u <- pu[first, c("key", "kind", "id", "start", "end")]
  u$pos <- pos[first]
  hand_drawn <- tapply(pu$hand_drawn[keyed], pu$key[keyed], any)
  node_row <- data_rows(u, nodes)
  u$shape <- nodes$shape[node_row]
  u$parent <- nodes$parent[node_row]
  u$hand_drawn <- unname(hand_drawn[u$key]) | nodes$look[node_row] %in% "handDrawn"
  u$name <- mermaid_name(u$kind, unit_tag(u))
  u
}

# The row of the node data each unit takes: the k-th unit drawn with an id
# (in paint order) takes the k-th node with that id, the last when there are
# fewer (two cards of one id each keep their own column). NA for an edge, an
# edge label and a unit the data does not know.
data_rows <- function(u, nodes) {
  drawn <- u$kind %in% c("node", "subgraph") & !is.na(u$id)
  k <- stats::ave(seq_along(u$id), ifelse(drawn, u$id, NA_character_), FUN = seq_along)
  rows_of <- split(seq_len(nrow(nodes)), factor(nodes$id, levels = unique(nodes$id)))
  purrr::map_int(seq_len(nrow(u)), function(i) {
    own <- if (drawn[[i]]) rows_of[[u$id[[i]]]]
    if (length(own) == 0L) NA_integer_ else own[[min(k[[i]], length(own))]]
  })
}

# A unit's name tag: an edge is <start>-<end>, its label <start>:<end>, and
# anything else, or an edge whose ends are unknown, its id.
unit_tag <- function(u) {
  known <- !is.na(u$start) & !is.na(u$end)
  joint <- c(edge = "-", edge_label = ":")[u$kind]
  ifelse(known & !is.na(joint), paste0(u$start, joint, u$end), u$id)
}

# ---- registered nodes --------------------------------------------------------

# Points that outline a piece: its path's end points, or its box corners.
piece_points <- function(path, x, y, w, h) {
  if (is.null(path)) {
    return(quick_tibble(x = c(x, x + w, x + w, x), y = c(y, y, y + h, y + h)))
  }
  path[path$cmd != "Z", c("x", "y")]
}

# The horizontal inset of a slanted or hexagonal outline, as the preset's
# adjust: the largest gap between the box side and the outline along its top
# and bottom edges, over the shorter box side.
inset_adj <- function(pts, box) {
  tol <- max(.tolerance$inset_px, .tolerance$inset_rel * box[[4]])
  top <- pts$x[pts$y <= box[[2]] + tol]
  bottom <- pts$x[pts$y >= box[[2]] + box[[4]] - tol]
  if (length(top) == 0L || length(bottom) == 0L || min(box[[3]], box[[4]]) <= 0) {
    return(numeric())
  }
  right <- box[[1]] + box[[3]]
  inset <- max(0, min(top) - box[[1]], right - max(top),
               min(bottom) - box[[1]], right - max(bottom))
  c(adj = round(100000 * inset / min(box[[3]], box[[4]])))
}

# The inset adjust of a slanted or hexagonal node, from the points that
# outline its shape pieces.
outline_inset_adj <- function(shapes, box) {
  pts <- purrr::list_rbind(purrr::pmap(
    list(shapes$path, shapes$x, shapes$y, shapes$w, shapes$h), piece_points))
  inset_adj(pts, box)
}

# How each registry `adj` kind is measured from the node's shape pieces.
.adj_measures <- list(
  none = function(shapes, box) numeric(),
  round = function(shapes, box) {
    r <- shapes$corner_r[!is.na(shapes$corner_r)]
    if (length(r) == 0L) numeric() else round_adj(r[[1]], box)
  },
  slant = outline_inset_adj,
  hex = outline_inset_adj,
  cap = function(shapes, box) {
    ry <- cap_depth(shapes, box)
    if (is.na(ry)) numeric() else c(adj = round(200000 * ry / min(box[[3]], box[[4]])))
  }
)

# The vertical radius of a cylinder's top ellipse as the drawing has it: the
# distance from the outline's start (the ellipse's left end, in Mermaid's
# cylinder path) up to the top of the box. NA when the drawing gives no cap
# (a start on the top edge, or a cap taller than half the shape).
cap_depth <- function(shapes, box) {
  path <- purrr::detect(shapes$path, function(p) !is.null(p) && nrow(p) > 0L)
  if (is.null(path) || path$cmd[[1]] != "M") return(NA_real_)
  ry <- path$y[[1]] - box[[2]]
  if (ry > .tolerance$flat_px && ry < box[[4]] / 2) ry else NA_real_
}

#' A node with a registered preset as ONE shape: the box of all its drawn
#' prims, the fill of the largest filled one, the outline of the last stroked
#' one, and all of the unit's text when it fits the figure's text rectangle
#' (or, for a preset that can be custom geometry, the figure's whole box: the
#' shape is then `freeform`, see fit_text())
#'
#' @param slack What the text's width is multiplied by for Word to set it
#'   (see fit_text()).
#' @return list(shape, free, extra): `shape` the one items row; `free` the
#'   unit's text pieces when they do not fit (they are then text boxes of
#'   their own, drawn over the shape), else none; `extra` the items that
#'   belong with the shape (a lined cylinder's second arc), in paint order
#'   after it. NULL for a figure kept only when its label fits
#'   (`fits_only`) whose label does not: the node is then drawn from its own
#'   outline, as an unregistered shape is.
#' @noRd
registered_item <- function(pu, reg, hand_drawn, name, slack = .text_slack$measured) {
  # An icon in the label is no part of the node's outline or paint.
  shapes <- pu[outline_pieces(pu), ]
  box <- union_box(box_matrix(shapes))

  filled <- which(!is.na(shapes$fill))
  fill_from <- if (length(filled) > 0L) {
    filled[[which.max(shapes$w[filled] * shapes$h[filled])]]
  } else NA_integer_
  stroked <- which(!is.na(shapes$stroke))
  stroke_from <- if (length(stroked) > 0L) max(stroked) else NA_integer_
  # The hand-drawn look paints the fill as hachure strokes, drawn first and
  # followed by the outline. Word has no hachure: the hatch's colour becomes
  # the fill, drawn as the line pattern nearest the strokes' direction and
  # density (hatch_style()). A
  # node with no fill (fill:none) is drawn as its outline alone, so a hatch
  # needs a stroke-only piece besides that outline.
  hachure <- is.na(fill_from) && hand_drawn && length(stroked) > 1L

  # A registered rect drawn with rounded corners (a state) keeps them.
  rounded_rect <- reg$prst == "rect" &&
    any(shapes$src == "rect" & !is.na(shapes$corner_r))
  prst <- if (rounded_rect) "roundRect" else reg$prst
  measure <- if (rounded_rect) "round" else reg$adj
  adj <- .adj_measures[[measure]](shapes, box)
  if (length(adj) == 0L && !is.na(reg$adj_default)) adj <- c(adj = reg$adj_default)

  texts <- pu[pu$kind == "text", ]
  fitted <- if (nrow(texts) > 0L) {
    rect <- figure_text_rect(prst, adj, box[[3]], box[[4]])
    fit_text(place_text(combine_texts(texts$text), box, rect = rect), box, prst, adj, slack)
  }
  text <- fitted$text
  held <- !is.null(fitted)
  if (isTRUE(reg$fits_only) && nrow(texts) > 0L && !held) return(NULL)

  paint <- paint_from(shapes, fill_from, stroke_from)
  fill_rule <- shapes$fill_rule[[if (is.na(fill_from)) 1L else fill_from]]
  if (hachure) paint[c("fill", "fill_a")] <- list(shapes$stroke[[1]], shapes$stroke_a[[1]])
  hatch <- if (hachure) {
    hatch_style(shapes$path[[1]], shapes$stroke_w[[1]], shapes$stroke[[1]])
  } else list(pattern = NA_character_, bg = NA_character_)

  shape <- rlang::exec(
    new_item,
    name = name, kind = "shape",
    x = box[[1]], y = box[[2]], w = box[[3]], h = box[[4]],
    prst = prst, !!!paint,
    fill_pattern = hatch$pattern, fill_bg = hatch$bg,
    label = if (held) paste(texts$label, collapse = "\n") else "",
    flip_h = reg$flip_h, flip_v = reg$flip_v, adj = list(adj),
    closed = TRUE, freeform = isTRUE(fitted$freeform), fill_rule = fill_rule,
    text = list(text),
    href = first_present(pu$href),
    depth = 0L
  )
  extra <- if (identical(prst, "flowChartMagneticDisk") && !hand_drawn) {
    lined_cylinder_arc(shapes, fill_from, stroke_from)
  }
  list(shape = shape, free = if (held) texts[0, ] else texts, extra = extra)
}

#' The second arc of a lined cylinder, which the preset (a plain cylinder)
#' lacks, as an item of its own: the last sub-path of the outline when that
#' is a separate open one, drawn with the node's stroke and no fill; NULL when
#' the outline has none
#' @param shapes The node's outline pieces.
#' @param fill_from,stroke_from The rows the node's paint comes from (NA: none).
#' @noRd
lined_cylinder_arc <- function(shapes, fill_from, stroke_from) {
  path <- shapes$path[[if (is.na(fill_from)) 1L else fill_from]]
  parts <- if (!is.null(path) && !is.na(stroke_from)) subpaths(path)
  if (length(parts) < 2L) return(NULL)
  arc <- parts[[length(parts)]]
  if (any(arc$cmd == "Z")) return(NULL)
  box <- path_bbox(arc)
  if (anyNA(box)) return(NULL)
  paint <- paint_from(shapes, NA_integer_, stroke_from)
  rlang::exec(new_item, name = "mermaid:shape", kind = "shape",
              x = box[[1]], y = box[[2]], w = box[[3]], h = box[[4]],
              !!!paint, path = list(arc), closed = FALSE, depth = 0L)
}

# ---- hand-drawn hatching -------------------------------------------------------

# Word's light line patterns, by the direction of their lines in degrees
# clockwise from the x axis with y down (as SVG measures), modulo 180: an
# "upward" diagonal runs up to the right. rough.js hatches at -41 degrees
# by default, which is the upward diagonal. The dark patterns (half covered)
# have the same names with "dk" for "lt".
.hatch_presets <- tibble::tibble(
  angle = c(0, 45, 90, 135),
  prst = c("ltHorz", "ltDnDiag", "ltVert", "ltUpDiag")
)

# Where the hatch's coverage (stroke width over line spacing) chooses the dark
# pattern, and where it also needs a background.
.hatch_dark_from <- 0.35
.hatch_backed_from <- 0.5

#' The preset pattern nearest the direction of a hatch's strokes, NA when
#' the strokes have no direction to measure
#' @noRd
hatch_pattern <- function(path) {
  ang <- stroke_direction(path)
  if (is.na(ang)) return(NA_character_)
  # Distance between line directions, which repeat every 180 degrees.
  gap <- abs(((.hatch_presets$angle - ang) + 90) %% 180 - 90)
  .hatch_presets$prst[[which.min(gap)]]
}

#' The pitch and doubling of a path's hatch lines: list(pitch, spread), px;
#' NA when fewer than two lines can be told apart
#'
#' `pitch` is the median distance, across the lines, between neighbouring
#' lines. Lines closer together than half the stroke width are one line
#' (rough.js draws each line twice); `spread` is the median, over the lines,
#' of the distance across them between the strokes counted as one (0 for a
#' line without a double).
#' @param stroke_w The strokes' width, px.
#' @noRd
hatch_layout <- function(path, stroke_w) {
  none <- list(pitch = NA_real_, spread = NA_real_)
  ang <- stroke_direction(path)
  if (is.na(ang)) return(none)
  seg <- path_segments(path)
  long <- sqrt((seg$x - seg$x0)^2 + (seg$y - seg$y0)^2) > 1e-9
  a <- ang * pi / 180
  across <- sort(seg$mx[long] * -sin(a) + seg$my[long] * cos(a))
  if (length(across) < 2L) return(none)
  line <- cumsum(c(TRUE, diff(across) > stroke_w / 2))
  centres <- as.numeric(tapply(across, line, mean))
  if (length(centres) < 2L) return(none)
  list(pitch = stats::median(diff(centres)),
       spread = stats::median(as.numeric(tapply(across, line, function(v) max(v) - min(v)))))
}

#' How a hand-drawn node's hatch is painted in Word: list(pattern, bg)
#'
#' The pattern follows the strokes' direction, and their coverage c (stroke
#' width plus the spread of a doubled line, over the pitch of the lines,
#' at most 1) chooses its density: below 0.35 (or when the
#' spacing cannot be measured) the light pattern; from 0.35 the dark one
#' (half covered); from 0.5 the dark one over a background of the hatch
#' colour blended over white with weight min(1, 2c - 1), so that the mean
#' tone is that of strokes covering c. `bg` is NA for a transparent
#' background; both NA when the strokes have no direction.
#' @param colour The hatch colour, "RRGGBB".
#' @noRd
hatch_style <- function(path, stroke_w, colour) {
  light <- hatch_pattern(path)
  if (is.na(light)) return(list(pattern = NA_character_, bg = NA_character_))
  layout <- hatch_layout(path, stroke_w)
  cover <- if (is.na(layout$pitch) || layout$pitch <= 0) 0 else
    min(1, (stroke_w + layout$spread) / layout$pitch)
  if (cover < .hatch_dark_from) return(list(pattern = light, bg = NA_character_))
  list(pattern = sub("^lt", "dk", light),
       bg = if (cover >= .hatch_backed_from) over_white(colour, min(1, 2 * cover - 1)) else NA_character_)
}

# Built once: the table is looked up for every node.
.shape_registry <- shape_registry()

registry_row <- function(shape) {
  reg <- .shape_registry
  hit <- match(shape, reg$shape, incomparables = NA)
  if (is.na(hit)) NULL else reg[hit, ]
}

