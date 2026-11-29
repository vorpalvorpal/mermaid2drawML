# R/emit.R
# Scene -> DrawingML: the scale, the items as wps:wsp shapes inside nested
# groups, shape ids, warnings. The tag markup itself is in R/dml.R and
# R/dml_text.R; the scene's columns are described at the top of R/scene.R.

#' Build the DrawingML for a Mermaid diagram
#'
#' Turns a rendered diagram into one Word paragraph holding the diagram as an
#' in-line group of editable shapes. Most users call [mermaid_to_word()] or
#' [body_add_mermaid()], which render the diagram and pass their `...` here.
#'
#' The diagram keeps Mermaid's proportions and is shrunk to fit the page if
#' it is larger; text shrinks with it. Main text below 7 pt signals a
#' `mermaid2drawml_small_text` warning, whose `points` field holds that size,
#' and parts of the diagram that cannot be drawn as shapes (`<use>`
#' elements, pictures the browser could not read, pictures left out with
#' `embed_images = FALSE`) a `mermaid2drawml_unsupported` one, whose `tags`
#' field names them: `"image"` for pictures, `"math"` for a formula Word
#' could not be given, which is written as plain text.
#'
#' Pictures and click links need parts of the Word document package that a
#' paragraph's XML cannot carry. The XML refers to them by placeholder ids,
#' listed in the result's `images` and `links`, and [body_add_mermaid()]
#' adds them to the document. When either has rows, the XML alone is not
#' complete: before inserting it yourself with [officer::body_add_xml()],
#' replace each image `rel_id` in the XML by the path of a PNG file holding
#' its `bytes` (officer then embeds the file when the document is saved), and
#' add each link as an external hyperlink relationship of the document body
#' (`officer::docx_body_relationship(doc)$add()`), replacing its `rel_id` by
#' that relationship's id. Or use `links = "field"` and
#' `embed_images = FALSE`, which give XML that needs nothing else.
#'
#' @param x A `mermaid_render` from [render_mermaid()], or the scene built
#'   from one (the `scene` field of a [mermaid_to_word()] result).
#' @param start_id Integer. Id of the drawing; its shapes take the following
#'   ids. Use the `next_id` of the previous diagram when one document holds
#'   several.
#' @param page_width_in,page_height_in Numeric, or `NULL` for the default. The
#'   space, in inches, the diagram may fill (default: A4 portrait with 1 inch
#'   margins). Each must be one finite positive number.
#' @param font_scale Numeric. Multiplies every text size. Values below 1 help
#'   when `word_font_family` is wider than the font Mermaid measured. Shapes
#'   do not grow with the text, so above 1 labels can leave their shapes.
#' @param word_font_family Character. Font for all text. Default `NULL`: the
#'   font the browser used, which is the one the labels were measured in.
#'   Equations (`$$...$$` formulas) stay in Cambria Math. Whether a label fits
#'   its shape is decided when the scene is built, from this font and
#'   `font_scale`. If `x` is a ready-made scene, it keeps the slack it was
#'   built with, and a `word_font_family` or `font_scale` given here does not
#'   change which labels fit.
#' @param align Horizontal alignment of the drawing: `"center"`, `"left"` or
#'   `"right"`.
#' @param max_scale Numeric. Largest size, as a multiple of Mermaid's own
#'   (96 px per inch, so 16 px text is 12 pt). Default `1` never enlarges a
#'   small diagram; `Inf` fills the page.
#' @param min_stroke_pt Numeric. Thinnest line drawn, in points (default
#'   0.75), so that lines stay visible on a shrunk diagram. When the floor
#'   lifts the diagram's thinnest line, the other lines are thickened in
#'   proportion, so they keep their widths relative to each other, but the
#'   lift takes no line above twice the floor nor above its width at
#'   Mermaid's own size.
#' @param alt_text Character. Alternative text for the drawing. Default
#'   `NULL`: the diagram's `accDescr`, else its `accTitle`, else none.
#' @param links How Mermaid's links (`click X href`; web and mail addresses
#'   only) are written: `"shape"` (default) makes each linked shape a click
#'   target, which needs a relationship in the document (see Details);
#'   `"field"` wraps the linked text in a Word `HYPERLINK` field, which needs
#'   nothing else but links only shapes that hold text; `"none"` leaves links
#'   out.
#' @param embed_images Logical. Draw the pictures the diagram holds (default
#'   `TRUE`), which need parts in the document (see Details); `FALSE` leaves
#'   them out with a `mermaid2drawml_unsupported` warning.
#' @param ... The arguments of earlier versions `ast`, `margin_in`,
#'   `default_fill`, `default_stroke`, `default_text_color` and
#'   `stroke_width_pt` are ignored with a warning (colours and line widths now
#'   come from the diagram itself). Anything else is an error.
#' @return A list: `xml`, the `<w:p>` for [officer::body_add_xml()];
#'   `next_id`, the first id the drawing did not use; `links`, a tibble of
#'   `rel_id` (the placeholder in the XML) and `url`, one row per linked URL;
#'   `images`, a tibble of `rel_id` (the placeholder) and `bytes` (a list of
#'   PNG files as raw vectors), one row per distinct picture. Both have no
#'   rows when the XML needs nothing else.
#' @export
build_diagram_xml <- function(x, start_id = 1L, page_width_in = NULL,
                              page_height_in = NULL, font_scale = 1,
                              word_font_family = NULL,
                              align = c("center", "left", "right"),
                              max_scale = 1, min_stroke_pt = 0.75,
                              alt_text = NULL, links = c("shape", "field", "none"),
                              embed_images = TRUE, ...) {
  check_dots(rlang::names2(list(...)))
  page_width_in <- page_size_in(page_width_in, .default_page_width_in)
  page_height_in <- page_size_in(page_height_in, .default_page_height_in)
  align <- match.arg(align)
  links <- match.arg(links)
  scene <- as_scene(x, text_slack(word_font_family, font_scale))
  items <- scene$items
  left_out <- !isTRUE(embed_images) && any(items$kind == "image")
  if (left_out) items <- without_images(items)
  settled <- settle_math(items)
  items <- settled$items
  warn_unsupported(unique(c(scene$unsupported, if (left_out) "image",
                            if (settled$broken) "math")))

  vb <- scene$viewbox
  scale <- diagram_scale(vb, page_width_in, page_height_in, max_scale)
  warn_small_text(main_half_points(items, scale, font_scale))

  start_id <- as.integer(start_id)
  parts <- package_parts(items, links, start_id)
  min_stroke <- min_stroke_pt * .emu_per_pt
  ctx <- list(
    scale = scale,
    min_stroke = min_stroke,
    stroke_lift = stroke_lift(thinnest_stroke(items), scale, min_stroke),
    style = list(scale = scale, font_scale = font_scale, font_family = word_font_family),
    click_id = parts$click_id, field_href = parts$field_href, image_id = parts$image_id
  )
  w <- emu_size(vb[[3]], scale)
  h <- emu_size(vb[[4]], scale)
  group <- dml_root_group(w, h, children_xml(items, NA_character_, vb[1:2], ctx))
  inline <- dml_inline(w, h, group,
                       descr = first_text(alt_text, scene$desc, scene$title) %||% "",
                       title = first_text(scene$title))
  drawing <- number_ids(dml_paragraph(align, inline, indents = FALSE, namespaces = TRUE,
                                      math = settled$any),
                        start_id)
  c(drawing, list(links = parts$links, images = parts$images))
}

# ---- arguments -----------------------------------------------------------------

.removed_args <- c("ast", "margin_in", "default_fill", "default_stroke",
                   "default_text_color", "stroke_width_pt")

# `...` exists only so that calls written for earlier versions keep working.
check_dots <- function(dot_names, call = rlang::caller_env()) {
  label <- ifelse(nzchar(dot_names), dot_names, paste0("..", seq_along(dot_names)))
  unknown <- label[!dot_names %in% .removed_args]
  if (length(unknown) > 0L) {
    cli::cli_abort("Unknown argument{?s} {.arg {unknown}}.",
                   class = "mermaid2drawml_unknown_arg", call = call)
  }
  removed <- intersect(dot_names, .removed_args)
  if (length(removed) > 0L) {
    cli::cli_warn(
      c("{.arg {removed}} {?is/are} no longer used and {?was/were} ignored.",
        i = "Colours, line widths and fonts now come from the diagram itself."),
      class = "mermaid2drawml_deprecated", call = call
    )
  }
  invisible(NULL)
}

# A scene passed in ready-made was built with its own slack.
as_scene <- function(x, slack = .text_slack$measured, call = rlang::caller_env()) {
  if (inherits(x, "mermaid_scene")) return(x)
  if (inherits(x, "mermaid_render")) return(build_scene(x, text_slack = slack))
  cli::cli_abort(
    "{.arg x} must be a {.cls mermaid_render} or {.cls mermaid_scene}, not {.obj_type_friendly {x}}.",
    class = "mermaid2drawml_bad_input", call = call
  )
}

# The first argument that is a non-empty string, or NULL.
first_text <- function(...) {
  purrr::detect(list(...), function(v) length(v) == 1L && !is.na(v) && nzchar(v))
}

warn_unsupported <- function(tags) {
  if (length(tags) == 0L) return(invisible(NULL))
  cli::cli_warn(
    "Left out what Word shapes cannot show: {.val {tags}}.",
    class = "mermaid2drawml_unsupported", tags = tags
  )
}

# ---- scale and units ---------------------------------------------------------

# A4 portrait inside 1 inch margins.
.default_page_width_in <- 6.27
.default_page_height_in <- 9.69

#' A page dimension: the default for NULL, else one finite positive number
#' @noRd
page_size_in <- function(value, default, arg = rlang::caller_arg(value),
                         call = rlang::caller_env()) {
  if (is.null(value)) return(default)
  if (!is.numeric(value) || length(value) != 1L || !is.finite(value) || value <= 0) {
    cli::cli_abort(
      "{.arg {arg}} must be one finite positive number of inches, or {.code NULL}.",
      class = "mermaid2drawml_bad_arg", call = call
    )
  }
  value
}

#' EMU per px: fit the page, never above max_scale times natural size
#'
#' A zero-size diagram constrains nothing, so it is drawn at natural size.
#' @noRd
diagram_scale <- function(vb, page_width_in, page_height_in, max_scale) {
  fit <- c(page_width_in * .emu_per_inch / vb[[3]],
           page_height_in * .emu_per_inch / vb[[4]],
           max_scale * .emu_per_px)
  fit <- fit[is.finite(fit) & fit > 0]
  if (length(fit) == 0L) .emu_per_px else min(fit)
}

# Whole EMU as a double: 2^31 EMU is only about 225 000 px, which a large
# diagram can pass.
emu <- function(px, scale) round(px * scale)

# Word rejects a zero extent.
emu_size <- function(px, scale) max(1, emu(px, scale))

# ---- line widths and line ends -----------------------------------------------

#' The thinnest stroke the drawing writes, px; NA when it strokes nothing
#' @noRd
thinnest_stroke <- function(items) {
  drawn <- !items$kind %in% c("group", "text", "image") & !is.na(items$stroke) &
    items$stroke_w > 0
  if (any(drawn)) min(items$stroke_w[drawn]) else NA_real_
}

#' How much the floor lifts the drawing's lines: the factor that brings the
#' thinnest one up to `min_stroke` (EMU) at `scale`, at least 1
#' @noRd
stroke_lift <- function(thinnest, scale, min_stroke) {
  if (is.na(thinnest)) return(1)
  max(1, min_stroke / (thinnest * scale))
}

#' The width a line of `w` px is written at, EMU
#'
#' Flooring every line at `min_stroke` alone would make a 4 px line and a
#' 1 px one the same on a shrunk diagram. Lines are lifted together by the
#' factor that brings the thinnest one to the floor, so they keep their
#' proportions, but the lift takes none above twice the floor (thick edges
#' beside small nodes looked heavy) nor above its width at natural size (or
#' at the drawing's scale, when that is larger). A line thicker than that by
#' plain scaling keeps its scaled width.
#' @noRd
line_emu <- function(w, ctx) {
  s <- ctx$scale
  scaled <- w * s
  lifted <- min(scaled * ctx$stroke_lift, .max_lift_floors * ctx$min_stroke,
                w * max(s, .emu_per_px))
  max(ctx$min_stroke, scaled, lifted)
}

# The lift takes no line above this many times the floor.
.max_lift_floors <- 2

# Word draws a line end k times max(line width, 2 pt) long and wide: k = 2,
# 3 and 5 for sm, med and lg. A size is given the class whose drawing it is
# nearest (the bounds are the geometric means of 2, 3 and 5).
.end_classes <- tibble::tibble(below = c(2.45, 3.87, Inf), class = c("sm", "med", "lg"))
# Word draws no end smaller than for a 2 pt line.
.end_floor_pt <- 2

#' Word's size class of a line end drawn `px` long (or wide) on a line
#' written `line_w` EMU wide, at `scale` EMU per px; "med" for an unknown size
#' @noRd
end_class <- function(px, scale, line_w) {
  if (is.na(px)) return("med")
  ratio <- px * scale / max(line_w, .end_floor_pt * .emu_per_pt)
  .end_classes$class[[match(TRUE, ratio < .end_classes$below)]]
}

# An item's line end sizes c(w, len), as a:headEnd / a:tailEnd write them.
end_sizes <- function(len_px, w_px, scale, line_w) {
  c(w = end_class(w_px, scale, line_w), len = end_class(len_px, scale, line_w))
}

# Whether an item has a line end at either end.
has_line_end <- function(it) !identical(it$head, "none") || !identical(it$tail, "none")

# ---- items -> markup ---------------------------------------------------------------

#' The markup of the items directly inside group `parent` (NA: the root),
#' placed relative to `origin` (root px), each group with its own children
#' @noRd
children_xml <- function(items, parent, origin, ctx) {
  # The rows are split by parent once, so that each group finds its children
  # without scanning every row.
  ctx$children <- rows_by_key(items$parent)
  group_children_xml(items, parent, origin, ctx)
}

group_children_xml <- function(items, parent, origin, ctx) {
  here <- ctx$children(parent)
  xml <- vapply(here, function(r) item_xml(item_row(items, r), items, origin, ctx), character(1))
  paste(xml, collapse = "")
}

# Row `r` of the items as a plain list, list columns unwrapped.
item_row <- function(items, r) lapply(items, `[[`, r)

# Every number an item puts in the markup. A non-finite one would be dropped
# or written as "NA", so the item is named in an error instead.
item_numbers <- function(it) {
  p <- it$path
  drawn <- if (!is.null(p)) p[p$cmd != "Z", ]
  curved <- if (!is.null(p)) p[p$cmd == "C", ]
  c(it$x, it$y, it$w, it$h, if (it$kind != "group") c(it$rot, it$stroke_w, it$text$insets),
    drawn$x, drawn$y, curved$x1, curved$y1, curved$x2, curved$y2)
}

check_item_finite <- function(it) {
  num <- item_numbers(it)
  if (!all(is.finite(num))) {
    cli::cli_abort("The item {.val {it$name}} has a position or size that is not a finite number.",
                   class = "mermaid2drawml_render_error")
  }
  it
}

item_xml <- function(it, items, origin, ctx) {
  check_item_finite(it)
  write <- .item_writers[[it$kind]] %||% shape_xml
  write(it, items, origin, ctx)
}

group_xml <- function(it, items, origin, ctx) {
  s <- ctx$scale
  dml_grp(it$name, emu(it$x - origin[[1]], s), emu(it$y - origin[[2]], s),
          emu_size(it$w, s), emu_size(it$h, s),
          group_children_xml(items, it$name, c(it$x, it$y), ctx))
}

# A picture is placed exactly as a shape is.
picture_xml <- function(it, items, origin, ctx) {
  s <- ctx$scale
  xfrm <- dml_xfrm(emu(it$x - origin[[1]], s), emu(it$y - origin[[2]], s),
                   emu_size(it$w, s), emu_size(it$h, s), rot = it$rot)
  dml_pic(it$name, xfrm, ctx$image_id(it$png), link = ctx$click_id(it$href))
}

# Item kinds with markup of their own; every other kind is a wps:wsp.
.item_writers <- list(group = group_xml, image = picture_xml)

# Word draws a custom dash in 100000ths of the line's written width.
.dash_unit <- 100000
# No dash or gap is written shorter than this.
.dash_min <- 1000

#' The a:custDash of a dashed item: a tibble of `d` and `sp`, one row per
#' dash and gap, in 100000ths of the written line width; NULL for a solid
#' line
#'
#' Mermaid's dash lengths are kept: each px is `scale` EMU, whatever the line
#' is lifted to. A dash array of odd length is taken twice over. With round
#' caps Word's dash is the visible one, caps included, so the caps are added
#' to it and taken from the gap; when they close a gap the line is solid.
#' @param dash Dash array, root px (dash, gap, dash, gap, ...).
#' @param cap "butt", "round" or "square".
#' @param w_px The stroke width, px.
#' @param line_w The written width, EMU.
#' @param scale EMU per px.
#' @noRd
custom_dash <- function(dash, cap, w_px, line_w, scale) {
  dash <- pmax(0, as.numeric(dash))
  if (length(dash) == 0L || !any(dash > 0) || !isTRUE(line_w > 0)) return(NULL)
  if (length(dash) %% 2L == 1L) dash <- rep(dash, 2L)
  dashes <- dash[c(TRUE, FALSE)] * scale
  gaps <- dash[c(FALSE, TRUE)] * scale
  cap_w <- if (identical(cap, "round")) w_px * scale else 0
  d <- (dashes + cap_w) / line_w * .dash_unit
  sp <- (gaps - cap_w) / line_w * .dash_unit
  if (any(sp <= 0)) return(NULL)
  tibble::tibble(d = pmax(.dash_min, round(d)), sp = pmax(.dash_min, round(sp)))
}

#' The geometry element of a drawn item: its preset, its outline in EMU
#' relative to its box, or a plain rectangle for a free text box
#' @noRd
geometry_xml <- function(it, w, h, s) {
  if (isTRUE(it$freeform) && it$prst %in% .freeform_presets) {
    return(dml_freeform_geom(it$prst, it$adj))
  }
  if (!is.na(it$prst)) return(dml_prst_geom(it$prst, it$adj))
  if (is.null(it$path)) return(dml_prst_geom("rect"))
  to_local <- function(path) path_map_points(path, function(x, y) list(x = (x - it$x) * s, y = (y - it$y) * s))
  local <- to_local(it$path)
  # A filled non-zero outline is written one a:path per loop (fill_loops()).
  # Word puts a line end on every sub-path of one a:path (a hand-drawn edge,
  # which rough.js strokes twice, would show four heads), so an item with a
  # line end is written one a:path per sub-path.
  # The loops are found in px (a revisit is within 0.01 px), then written in EMU.
  loops <- fill_loops(it)
  if (length(loops) > 1L) return(dml_cust_geom(local, w, h, parts = purrr::map(loops, to_local)))
  dml_cust_geom(local, w, h, split = has_line_end(it))
}

#' The a:paths a filled outline is written as, one per same-winding loop
#'
#' SVG fills by the non-zero rule: loops that all wind the same way (a
#' subroutine's inner and outer rectangle, a cylinder's top ellipse and its
#' body) are filled everywhere. Word fills one a:path by the even-odd rule,
#' leaving doubly covered parts empty, but fills each of several a:paths on
#' its own. Mermaid draws such figures as one sub-path that returns to a
#' vertex it has visited and carries on, so the outline is cut into loops
#' (path_loops()), not just by sub-path. A loop wound the other way (a real
#' hole) stays in the a:path of the loop that contains it, and a loop of no
#' area stays with the loop it hangs from. An even-odd or unfilled outline is
#' written as it came.
#' @return A list of paths, one per a:path, or NULL when the outline is
#'   written whole.
#' @noRd
fill_loops <- function(it) {
  if (is.na(it$fill) || !identical(it$fill_rule, "nonzero") || is.null(it$path)) return(NULL)
  group_loops(path_loops(it$path))
}

# Two points are one vertex when they lie within this many px.
.vertex_tol <- 0.01
# A loop whose area is below this many px squared has no area.
.area_tol <- 1e-6

#' A path cut into closed loops
#'
#' Walking each sub-path, whenever the current point coincides with a vertex
#' already on the open chain, the segments since that vertex are cut out as a
#' loop of their own and the walk carries on from that vertex. What remains
#' at the end of the sub-path is the last loop, closed only if the source
#' closed the sub-path.
#' @return A list of paths: the loops, in the order they were cut.
#' @noRd
path_loops <- function(path) {
  purrr::list_flatten(purrr::map(subpaths(path), sub_path_loops))
}

sub_path_loops <- function(sp) {
  step <- function(state, i) {
    chain <- state$chain
    near <- which(hypot(sp$x[chain] - sp$x[i], sp$y[chain] - sp$y[i]) <= .vertex_tol)
    if (length(near) == 0L) return(list(chain = c(chain, i), cut = state$cut))
    k <- max(near)
    loop <- list(start = chain[k], rows = c(chain[-seq_len(k)], i), closed = TRUE)
    list(chain = chain[seq_len(k)], cut = c(state$cut, list(loop)))
  }
  segs <- which(sp$cmd %in% c("L", "C"))
  end <- purrr::reduce(segs, step, .init = list(chain = 1L, cut = list()))
  last <- if (length(end$chain) > 1L) {
    list(list(start = end$chain[1L], rows = end$chain[-1L], closed = any(sp$cmd == "Z")))
  }
  purrr::map(c(end$cut, last), function(l) loop_path(sp, l$start, l$rows, l$closed))
}

# A loop as a path: a moveTo at its start vertex and its segments, closed
# only if it ends where it starts or the source closed it. Word strokes an
# a:close, so closing an open loop would draw a chord; it fills an open one
# across its mouth without drawing that edge.
loop_path <- function(sp, start, rows, closed) {
  purrr::list_rbind(list(
    path_tbl("M", x = sp$x[start], y = sp$y[start]),
    sp[rows, ],
    if (closed) path_tbl("Z")
  ))
}

hypot <- function(dx, dy) sqrt(dx^2 + dy^2)

#' Loops grouped into the a:paths they are written as
#'
#' The loops that wind as the largest one does each get an a:path. A loop
#' wound the other way goes into the smallest of those that contains it (a
#' hole), or is an a:path of its own when none does. A loop of no area is
#' written, unclosed, in the a:path of the loop before it (the first, if it
#' comes first).
#' @return A list of paths, or NULL when there is one a:path.
#' @noRd
group_loops <- function(loops) {
  areas <- purrr::map_dbl(loops, signed_area)
  solid <- abs(areas) > .area_tol
  if (sum(solid) < 2L) return(NULL)
  main <- solid & sign(areas) == sign(areas[which.max(abs(areas))])
  host <- seq_along(loops)
  host[!main & solid] <- purrr::map_int(which(!main & solid), function(i) {
    inside <- which(main & purrr::map_lgl(seq_along(loops), function(j) loop_contains(loops[[j]], loops[[i]])))
    if (length(inside) == 0L) i else inside[which.min(abs(areas[inside]))]
  })
  # A loop of no area follows the last loop with area before it.
  prev <- cummax(ifelse(solid, seq_along(loops), 0L))
  nxt <- which(solid)[1L]
  host[!solid] <- ifelse(prev[!solid] > 0L, host[pmax(prev[!solid], 1L)], host[nxt])
  heads <- sort(unique(host[solid & host == seq_along(loops)]))
  purrr::map(heads, function(h) {
    mine <- which(host == h)
    purrr::list_rbind(purrr::map(mine, function(i) {
      if (solid[i]) loops[[i]] else loops[[i]][loops[[i]]$cmd != "Z", ]
    }))
  })
}

# Whether the average of a loop's vertices lies inside another loop's polygon.
loop_contains <- function(outer, inner) {
  pts <- function(l) l[l$cmd != "Z", ]
  o <- pts(outer)
  i <- pts(inner)
  px <- mean(i$x)
  py <- mean(i$y)
  j <- c(nrow(o), seq_len(nrow(o) - 1L))
  crosses <- (o$y > py) != (o$y[j] > py) &
    px < (o$x[j] - o$x) * (py - o$y) / (o$y[j] - o$y) + o$x
  sum(crosses, na.rm = TRUE) %% 2L == 1L
}

# The signed area of a loop's polygon through its points (control points
# of curves included): positive when it runs clockwise with y down.
signed_area <- function(path) {
  pts <- path[path$cmd != "Z", ]
  x <- as.vector(t(cbind(pts$x1, pts$x2, pts$x)))
  y <- as.vector(t(cbind(pts$y1, pts$y2, pts$y)))
  keep <- !is.na(x) & !is.na(y)
  x <- x[keep]
  y <- y[keep]
  n <- length(x)
  if (n < 3L) return(0)
  next_i <- c(seq_len(n)[-1L], 1L)
  sum(x * y[next_i] - x[next_i] * y) / 2
}

# A connector cannot hold text or a fill, so an open outline that took a label
# or is filled stays a shape.
shape_role <- function(it) {
  if (it$kind == "text") return("text_box")
  if (isFALSE(it$closed) && is.na(it$fill) && is.null(it$text)) "connector" else "shape"
}

# Whether an item is a free text box written wider and wrapped (X3).
widened <- function(it) it$kind == "text" && it$text$align %in% c("center", "right")

# Whether an item is a free text box holding a formula. Word's formula can be
# a quarter taller than the browser's, and a text box shorter than the
# formula clips it: such a box is written 1.3 times as tall about its centre,
# and a left-aligned one is widened (to the right) like the others.
math_box <- function(it) it$kind == "text" && text_has_math(it$text)

# Whether an item's box is written wider than the browser's: widened() ones,
# which Word wraps, and a left-aligned formula box, which it does not.
wider <- function(it) widened(it) || math_box(it)

# The box c(x, y, w, h), root px, an item is written in. A free text box is
# unwrapped, so Word sets its text from the left edge: a centred or right-
# aligned one is written wider and wrapped, about the same centre or right
# edge, so that text Word sets wider than the browser measured does not
# drift. The extra width is invisible (no fill, no line). A rotated box
# turns about its centre, so a right edge is kept by moving the centre back
# along the text's own direction.
written_box <- function(it, style) {
  box <- c(it$x, it$y, it$w, it$h)
  if (!wider(it)) return(box)
  wide <- it$w * as.numeric(text_slack(style$font_family, style$font_scale)) * 1.25 + 4
  tall <- if (math_box(it)) it$h * 1.3 else it$h
  # the edge that stays: the right one, the left one, else the centre
  back <- switch(it$text$align, right = (wide - it$w) / 2, left = -(wide - it$w) / 2, 0)
  a <- it$rot * pi / 180
  centre <- c(it$x + it$w / 2, it$y + it$h / 2) - back * c(cos(a), sin(a))
  c(centre[[1]] - wide / 2, centre[[2]] - tall / 2, wide, tall)
}

# The span c(left, right), across, px, that Word centres an item's text in:
# a merged text's body is the shape less the text rectangle's gap and the
# insets, a free text's its own box.
text_body <- function(it) {
  if (it$kind == "text") return(c(it$text$box[[1]], it$text$box[[1]] + it$text$box[[3]]))
  gap <- if (isTRUE(it$freeform)) NA_real_ else
    figure_text_rect(it$prst, it$adj, it$w, it$h)[["offset"]]
  body_span(c(it$x, it$y, it$w, it$h), it$text$insets, if (is.na(gap)) 0 else gap)
}

shape_xml <- function(it, items, origin, ctx) {
  s <- ctx$scale
  free_text <- it$kind == "text"
  box <- written_box(it, ctx$style)
  w <- emu_size(box[[3]], s)
  h <- emu_size(box[[4]], s)
  stroked <- !free_text && !is.na(it$stroke)
  line_w <- if (stroked) line_emu(it$stroke_w, ctx) else 0
  frame <- list(box = c(it$x, it$y, it$w, it$h), rot = it$rot, flip_h = it$flip_h,
                flip_v = it$flip_v)
  sp_pr <- c(
    dml_xfrm(emu(box[[1]] - origin[[1]], s), emu(box[[2]] - origin[[2]], s), w, h,
             rot = it$rot, flip_h = it$flip_h, flip_v = it$flip_v),
    geometry_xml(it, w, h, s),
    paint_xml(if (free_text) NA_character_ else it$fill, it$fill_a, it$fill_grad,
              it$fill_pattern, frame, bg = if (!free_text) it$fill_bg),
    dml_ln(line_w,
           if (stroked) paint_xml(it$stroke, it$stroke_a, it$stroke_grad, NA_character_, frame),
           dash = custom_dash(it$dash, it$cap, it$stroke_w, line_w, s),
           cap = it$cap, join = it$join, miter_limit = it$miter_limit,
           head = it$head, tail = it$tail,
           head_size = end_sizes(it$head_len, it$head_w, s, line_w),
           tail_size = end_sizes(it$tail_len, it$tail_w, s, line_w))
  )
  has_text <- !is.null(it$text) && length(it$text$rows) > 0L
  wrapped <- isTRUE(it$text$wrap) || widened(it)
  dml_wsp(
    it$name, shape_role(it), sp_pr,
    txbx = if (has_text) {
      dml_txbx(it$text, ctx$style, body = text_body(it), wrapped = wrapped,
               href = ctx$field_href(it$href))
    },
    body_pr = if (has_text) {
      dml_body_pr(emu(it$text$insets, s), it$text$valign, wrap = wrapped)
    } else {
      xml_tag("wps:bodyPr")
    },
    link = ctx$click_id(it$href)
  )
}

# ---- paint ---------------------------------------------------------------------

#' How a fill or stroke is painted: "none", "solid", "pattern", "linear" or
#' "radial". A gradient of one colour throughout is solid.
#' @noRd
paint_kind <- function(color, grad, pattern) {
  if (is.na(color)) return("none")
  if (!is.na(pattern)) return("pattern")
  if (is.null(grad) || one_colour(grad$stops)) return("solid")
  grad$type
}

one_colour <- function(stops) {
  nrow(vctrs::vec_unique(stops[c("color", "alpha")])) == 1L
}

#' The fill element of a fill or stroke
#' @param frame list(box = c(x, y, w, h), rot, flip_h, flip_v) in root px:
#'   the item a gradient is expressed in.
#' @param bg The background colour of a pattern, "RRGGBB", NA for none.
#' @noRd
paint_xml <- function(color, alpha, grad, pattern, frame, bg = NA_character_) {
  paint <- list(color = color, alpha = alpha, grad = grad, pattern = pattern, bg = bg %||% NA_character_)
  .paint_writers[[paint_kind(color, grad, pattern)]](paint, frame)
}

.paint_writers <- list(
  none = function(paint, frame) dml_fill(NA_character_),
  solid = function(paint, frame) {
    # A one-colour gradient is drawn in its stops' colour.
    s <- paint$grad$stops
    if (is.null(s)) dml_fill(paint$color, paint$alpha) else dml_fill(s$color[[1]], s$alpha[[1]])
  },
  pattern = function(paint, frame) dml_patt_fill(paint$pattern, paint$color, paint$alpha, paint$bg),
  linear = function(paint, frame) {
    g <- linear_in_frame(paint$grad, frame)
    dml_grad_fill(g$stops, ang = g$ang)
  },
  radial = function(paint, frame) {
    g <- radial_in_frame(paint$grad, frame)
    dml_grad_fill(g$stops, fill_to_rect = g$fill_to_rect)
  }
)

#' A root-space point in an item's own frame: unturned by its rotation and
#' mirrored by its flips about its centre. Word turns and mirrors a shape's
#' fill with the shape, so a gradient given in this frame is drawn where the
#' SVG drew it.
#' @noRd
frame_point <- function(pt, frame) {
  b <- frame$box
  centre <- c(b[[1]] + b[[3]] / 2, b[[2]] + b[[4]] / 2)
  r <- -frame$rot * pi / 180
  v <- pt - centre
  v <- c(v[[1]] * cos(r) - v[[2]] * sin(r), v[[1]] * sin(r) + v[[2]] * cos(r))
  centre + v * ifelse(c(isTRUE(frame$flip_h), isTRUE(frame$flip_v)), -1, 1)
}

#' A linear gradient in an item's frame: its angle (60000ths of a degree
#' clockwise) and its stops re-expressed along the box's extent in that
#' direction, as DrawingML spans a linear gradient over the whole box
#' @noRd
linear_in_frame <- function(g, frame) {
  p1 <- frame_point(g$p1, frame)
  p2 <- frame_point(g$p2, frame)
  d <- p2 - p1
  len <- sqrt(sum(d^2))
  if (!isTRUE(len > 0)) d <- c(1, 0)
  u <- d / sqrt(sum(d^2))
  b <- frame$box
  corners <- rbind(c(b[[1]], b[[2]]), c(b[[1]] + b[[3]], b[[2]]),
                   c(b[[1]], b[[2]] + b[[4]]), c(b[[1]] + b[[3]], b[[2]] + b[[4]]))
  proj <- as.vector(corners %*% u)
  extent <- max(proj) - min(proj)
  along <- sum(p1 * u) + g$stops$o * len
  share <- if (extent > 0) (along - min(proj)) / extent else g$stops$o
  ang <- round((atan2(u[[2]], u[[1]]) * 180 / pi) %% 360 * 60000) %% 21600000
  list(ang = ang, stops = with_middle_stop(grad_stops(g$stops, pmin(1, pmax(0, share)))))
}

#' A radial gradient in an item's frame: its centre as a:fillToRect insets
#' from the box's sides. Word's circular path fill only approximates SVG's
#' circle, so the stops keep their own offsets.
#' @noRd
radial_in_frame <- function(g, frame) {
  c0 <- frame_point(g$c, frame)
  b <- frame$box
  w <- if (b[[3]] > 0) b[[3]] else 1
  h <- if (b[[4]] > 0) b[[4]] else 1
  ftr <- c((c0[[1]] - b[[1]]) / w, (c0[[2]] - b[[2]]) / h,
           (b[[1]] + b[[3]] - c0[[1]]) / w, (b[[2]] + b[[4]] - c0[[2]]) / h) * 100000
  list(fill_to_rect = ftr, stops = grad_stops(g$stops, g$stops$o))
}

# Word draws a gradient's stops opaque whatever their a:alpha, so each stop
# is written as its colour seen over white (a see-through gradient is also
# painted beneath its siblings: see_through_beneath(), R/assemble.R).
grad_stops <- function(stops, share) {
  vctrs::new_data_frame(list(pos = share * 100000,
                             color = over_white(stops$color, stops$alpha),
                             alpha = rep(1, nrow(stops))))
}

# Word blends exactly two stops in linear light, and three or more in sRGB as
# the browser does: two stops get a third between them, at the mean position,
# in the mean of the two written colours.
with_middle_stop <- function(stops) {
  if (nrow(stops) != 2L) return(stops)
  mean_channels <- floor(rowMeans(cbind(hex_channels(stops$color[[1]]),
                                        hex_channels(stops$color[[2]]))) + 0.5)
  middle <- vctrs::new_data_frame(list(
    pos = mean(stops$pos), color = paste(sprintf("%02X", as.integer(mean_channels)), collapse = ""),
    alpha = 1))
  vctrs::vec_rbind(stops[1, ], middle, stops[2, ])
}

#' Colours "RRGGBB" of alpha `alpha` as they look over white: c * a + 255 *
#' (1 - a) per channel, rounded
#' @noRd
over_white <- function(color, alpha) {
  n <- length(color)
  a <- rep(ifelse(is.na(alpha), 1, pmin(1, pmax(0, alpha))), each = 3L)
  hex <- substring(rep(color, each = 3L), rep(c(1L, 3L, 5L), n), rep(c(2L, 4L, 6L), n))
  mixed <- round(strtoi(hex, 16L) * a + 255 * (1 - a))
  vapply(split(sprintf("%02X", as.integer(mixed)), rep(seq_len(n), each = 3L)),
         paste, character(1), collapse = "", USE.NAMES = FALSE)
}

# ---- links and pictures ----------------------------------------------------------
#
# A picture and a click link each need a relationship in the document
# package, which a drawing's XML cannot add. The XML refers to them by
# placeholder ids, listed with what they stand for; body_add_mermaid() puts
# them into the document. Placeholders hold the drawing's start id, so the
# diagrams of one document have different ones, and never look like the
# rId<n> ids officer and Word give.

.placeholder_prefix <- "rIdM2D"

placeholder_ids <- function(start_id, kind, n) {
  paste0(.placeholder_prefix, start_id, kind, seq_len(n))
}

# How each `links` mode writes an item's link: as its shape's click target
# (`click`), as a field around its text (`field`), or not at all.
.link_modes <- list(
  shape = c(click = TRUE, field = FALSE),
  field = c(click = FALSE, field = TRUE),
  none = c(click = FALSE, field = FALSE)
)

#' The package parts a drawing refers to: `links` (rel_id, url) and
#' `images` (rel_id, bytes), one row per distinct URL or picture in
#' document order, and look-ups from an item's href or bytes to what its
#' markup writes (NULL for nothing)
#' @noRd
package_parts <- function(items, links, start_id) {
  mode <- .link_modes[[links]]
  drawn <- items$kind != "group"
  urls <- if (mode[["click"]]) unique(stats::na.omit(items$href[drawn])) else character()
  link_tbl <- tibble::tibble(rel_id = placeholder_ids(start_id, "L", length(urls)), url = urls)
  pictures <- vctrs::vec_unique(items$png[items$kind == "image"])
  image_tbl <- tibble::tibble(rel_id = placeholder_ids(start_id, "I", length(pictures)),
                              bytes = pictures)
  list(
    links = link_tbl, images = image_tbl,
    click_id = function(href) {
      if (!is.na(href) && mode[["click"]]) link_tbl$rel_id[[match(href, link_tbl$url)]]
    },
    field_href = function(href) if (!is.na(href) && mode[["field"]]) href,
    image_id = function(bytes) image_tbl$rel_id[[vctrs::vec_match(list(bytes), pictures)]]
  )
}

#' Items without their pictures, and without the groups left holding
#' nothing drawn
#' @noRd
without_images <- function(items) {
  items <- items[items$kind != "image", ]
  g <- items$kind == "group"
  parent_of <- stats::setNames(items$parent[g], items$name[g])
  live <- holding_groups(unique(stats::na.omit(items$parent[!g])), parent_of)
  items[!g | items$name %in% live, ]
}

# Groups `live` and every group above them.
holding_groups <- function(live, parent_of) {
  up <- setdiff(stats::na.omit(unname(parent_of[live])), live)
  if (length(up) == 0L) live else holding_groups(c(live, up), parent_of)
}

# ---- ids ---------------------------------------------------------------------------

#' Number the id marks of a finished drawing in document order
#'
#' The docPr comes first and takes `start_id`, every cNvPr the next integer.
#' @return list(xml, next_id).
#' @noRd
number_ids <- function(xml, start_id) {
  marks <- gregexpr(.id_mark, xml, fixed = TRUE)
  n <- sum(marks[[1]] > 0L)
  regmatches(xml, marks) <- list(as.character(start_id + seq_len(n) - 1L))
  list(xml = xml, next_id = start_id + n)
}
