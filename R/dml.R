# R/dml.R
# Pure DrawingML / WordprocessingML tag builders. Each XML construct is
# written in one place, and every attribute value goes through attr_value()
# and so through xml_escape(). Lengths given to these builders are already
# EMU; the conversion from scene px is in R/emit.R.
#
# Word is fussy about the wrapper (MS-ODRAWXML 2.16.1); this is the markup
# it is known to accept:
#   - the root wpg:wgp (directly in a:graphicData) has NO cNvPr;
#   - every nested wpg:grpSp MUST have one;
#   - element order: cNvPr, cNvGrpSpPr, grpSpPr, children;
#   - the drawing must sit in mc:AlternateContent / mc:Choice Requires="wpg",
#     or Word does not activate its wpg handler and nested groups vanish.

.dml_namespaces <- c(
  "xmlns:wpg" = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
  "xmlns:wps" = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  "xmlns:wp"  = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  "xmlns:a"   = "http://schemas.openxmlformats.org/drawingml/2006/main",
  "xmlns:w"   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "xmlns:r"   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  "xmlns:mc"  = "http://schemas.openxmlformats.org/markup-compatibility/2006",
  "xmlns:pic" = "http://schemas.openxmlformats.org/drawingml/2006/picture",
  "xmlns:w14" = "http://schemas.microsoft.com/office/word/2010/wordml"
)

# The namespace of Word's equations, declared only when the drawing has one.
.math_namespace <- c("xmlns:m" = "http://schemas.openxmlformats.org/officeDocument/2006/math")

# ---- generic element ---------------------------------------------------------

# Marks a shape id that R/emit.R numbers once the whole drawing exists. The
# character is one xml_escape() removes, so no escaped text can contain it.
.id_mark <- "\u0001"

#' An id attribute value to be numbered later (see number_ids())
#' @noRd
dml_id <- function() structure(.id_mark, class = "dml_id")

# Attribute values: whole numbers for every number (EMU, half-points, angles;
# a double such as 1e5 would otherwise print in scientific notation), "1"/"0"
# for logicals, escaped text for the rest.
attr_value <- function(v) {
  if (inherits(v, "dml_id")) return(unclass(v))
  if (is.logical(v)) return(if (v) "1" else "0")
  if (is.numeric(v)) return(whole_number(v))
  attr_escape(as.character(v))
}

# White space other than the space is changed to a space when an XML parser
# normalises an attribute, so line breaks and tabs are written as references.
.attr_white_space <- c("\n" = "&#10;", "\r" = "&#13;", "\t" = "&#9;")

attr_escape <- function(text) {
  text <- xml_escape(text)
  purrr::reduce2(names(.attr_white_space), .attr_white_space,
                 function(acc, ch, ref) gsub(ch, ref, acc, fixed = TRUE),
                 .init = text)
}

#' One XML element
#'
#' @param .tag Tag name with its prefix (dotted, so that `name` can be an
#'   attribute).
#' @param ... Attributes as named arguments; a NULL or NA value leaves the
#'   attribute out.
#' @param .children Character vector of child markup, or NULL for an empty
#'   (self-closing) element.
#' @noRd
xml_tag <- function(.tag, ..., .children = NULL) {
  # Base iteration: this is called for every element of a drawing, and
  # purrr's per-call checks cost more than the work.
  attrs <- list(...)
  given <- vapply(attrs, function(v) !is.null(v) && !(length(v) == 1L && is.na(v)), logical(1))
  attrs <- attrs[given]
  attr_str <- if (length(attrs) == 0L) "" else {
    paste0(" ", names(attrs), "=\"", vapply(attrs, attr_value, character(1)), "\"",
           collapse = "")
  }
  if (length(.children) == 0L) return(paste0("<", .tag, attr_str, "/>"))
  paste0("<", .tag, attr_str, ">", paste(.children, collapse = ""), "</", .tag, ">")
}

# ---- geometry ------------------------------------------------------------------

#' a:xfrm: offset and size in EMU, rotation in degrees clockwise
#'
#' `child = TRUE` adds a group's child offset and extent, equal to its own
#' size at origin 0: its children keep diagram coordinates relative to the
#' group's box.
#' @noRd
dml_xfrm <- function(x, y, w, h, rot = 0, flip_h = FALSE, flip_v = FALSE,
                     child = FALSE) {
  # DrawingML wants 60000ths of a degree in [0, 21600000).
  rot60k <- round(rot * 60000) %% 21600000
  xml_tag(
    "a:xfrm",
    rot = if (isTRUE(rot60k != 0)) rot60k,
    flipH = if (isTRUE(flip_h)) TRUE, flipV = if (isTRUE(flip_v)) TRUE,
    .children = c(
      xml_tag("a:off", x = x, y = y),
      xml_tag("a:ext", cx = w, cy = h),
      if (child) xml_tag("a:chOff", x = 0, y = 0),
      if (child) xml_tag("a:chExt", cx = w, cy = h)
    )
  )
}

# Presets whose adjust list must name more guides than the package sets,
# with each guide's default. Word refuses to open a document whose hexagon
# has `adj` without `vf`.
.preset_guides <- list(hexagon = c(adj = 25000, vf = 115470))

#' A preset's adjust values completed with the guides Word also needs: none
#' added to an empty list, which means the preset's defaults
#' @noRd
complete_guides <- function(prst, adj) {
  all <- .preset_guides[[prst]]
  if (length(adj) == 0L || is.null(all)) return(adj)
  missing <- setdiff(names(all), names(adj))
  c(adj, all[missing])[union(names(all), names(adj))]
}

#' a:prstGeom with its adjust values (a named numeric vector)
#' @noRd
dml_prst_geom <- function(prst, adj = numeric()) {
  adj <- complete_guides(prst, adj)
  gds <- purrr::imap_chr(as.list(adj), function(v, nm) {
    xml_tag("a:gd", name = nm, fmla = paste("val", whole_number(v)))
  })
  xml_tag("a:prstGeom", prst = prst,
          .children = xml_tag("a:avLst", .children = unname(gds)))
}

# ---- a preset as custom geometry -----------------------------------------------
#
# A figure whose label fits its box but not Word's text rectangle for the
# preset is written as custom geometry, whose text rectangle is the whole box.
# Each entry holds the preset's own guides (its default adjust values `av`
# and its guide formulas `gd`, as in presetShapeDefinitions.xml) and its path
# as `ops`, so that the outline is the preset's point for point.

path_move <- function(x, y) xml_tag("a:moveTo", .children = pt_ref(x, y))
path_line <- function(x, y) xml_tag("a:lnTo", .children = pt_ref(x, y))
path_arc <- function(wr, hr, st, sw) xml_tag("a:arcTo", wR = wr, hR = hr, stAng = st, swAng = sw)
pt_ref <- function(x, y) xml_tag("a:pt", x = x, y = y)

freeform_geoms <- function() list(
  ellipse = list(
    av = numeric(), gd = character(),
    ops = c(path_move("l", "vc"), path_arc("wd2", "hd2", "cd2", "cd4"),
            path_arc("wd2", "hd2", "3cd4", "cd4"), path_arc("wd2", "hd2", "0", "cd4"),
            path_arc("wd2", "hd2", "cd4", "cd4"))
  ),
  diamond = list(
    av = numeric(), gd = character(),
    ops = c(path_move("l", "vc"), path_line("hc", "t"), path_line("r", "vc"),
            path_line("hc", "b"))
  ),
  hexagon = list(
    av = c(adj = 25000, vf = 115470),
    gd = c(maxAdj = "*/ 50000 w ss", a = "pin 0 adj maxAdj", shd2 = "*/ hd2 vf 100000",
           x1 = "*/ ss a 100000", x2 = "+- r 0 x1", dy1 = "sin shd2 3600000",
           y1 = "+- vc 0 dy1", y2 = "+- vc dy1 0"),
    ops = c(path_move("l", "vc"), path_line("x1", "y1"), path_line("x2", "y1"),
            path_line("r", "vc"), path_line("x2", "y2"), path_line("x1", "y2"))
  ),
  roundRect = list(
    av = c(adj = 16667),
    gd = c(a = "pin 0 adj 50000", x1 = "*/ ss a 100000", x2 = "+- r 0 x1", y2 = "+- b 0 x1"),
    ops = c(path_move("l", "x1"), path_arc("x1", "x1", "cd2", "cd4"), path_line("x2", "t"),
            path_arc("x1", "x1", "3cd4", "cd4"), path_line("r", "y2"),
            path_arc("x1", "x1", "0", "cd4"), path_line("x1", "b"),
            path_arc("x1", "x1", "cd4", "cd4"))
  ),
  parallelogram = list(
    av = c(adj = 25000),
    gd = c(maxAdj = "*/ 100000 w ss", a = "pin 0 adj maxAdj", x2 = "*/ ss a 100000",
           x5 = "+- r 0 x2"),
    ops = c(path_move("l", "b"), path_line("x2", "t"), path_line("r", "t"),
            path_line("x5", "b"))
  ),
  trapezoid = list(
    av = c(adj = 25000),
    gd = c(maxAdj = "*/ 50000 w ss", a = "pin 0 adj maxAdj", x2 = "*/ ss a 100000",
           x3 = "+- r 0 x2"),
    ops = c(path_move("l", "b"), path_line("x2", "t"), path_line("x3", "t"),
            path_line("r", "b"))
  )
)

#' A preset drawn as a:custGeom: its guides and outline written out, the
#' text rectangle the whole box
#'
#' @param prst One of the names of .freeform_presets.
#' @param adj The item's adjust values (a named numeric vector); the preset's
#'   default for a guide it does not give.
#' @noRd
dml_freeform_geom <- function(prst, adj = numeric()) {
  geom <- freeform_geoms()[[prst]]
  av <- geom$av
  av[intersect(names(av), names(adj))] <- adj[intersect(names(av), names(adj))]
  guide <- function(fmla, name) xml_tag("a:gd", name = name, fmla = fmla)
  xml_tag("a:custGeom", .children = c(
    xml_tag("a:avLst", .children = purrr::imap_chr(as.list(av), function(v, nm) {
      guide(paste("val", whole_number(v)), nm)
    }) |> unname()),
    xml_tag("a:gdLst", .children = purrr::imap_chr(as.list(geom$gd), guide) |> unname()),
    xml_tag("a:ahLst"), xml_tag("a:cxnLst"),
    xml_tag("a:rect", l = "l", t = "t", r = "r", b = "b"),
    xml_tag("a:pathLst", .children = xml_tag("a:path", .children = c(geom$ops, "<a:close/>")))
  ))
}

# A point list, vectorised over its coordinates.
dml_pts <- function(x, y) sprintf("<a:pt x=\"%s\" y=\"%s\"/>", whole_number(x), whole_number(y))

#' a:custGeom with one a:path, or one per sub-path
#'
#' @param path Segments as in R/geometry.R (`cmd` M/L/C/Z, control points
#'   `x1`..`y2`, end point `x`, `y`), already in EMU relative to the box.
#' @param w,h The box in EMU (the path's coordinate space).
#' @param split TRUE writes each sub-path (each run from a moveTo) as an
#'   a:path of its own. Word puts a line end on every sub-path of one
#'   a:path, but only on the first path's start and the last path's end of
#'   several; a filled shape keeps one a:path, so that its holes stay holes,
#'   unless it is filled by the non-zero rule (see fill_loops(), R/emit.R).
#' @param parts A list of paths to write as the a:paths, in place of `path`
#'   (fill_loops()).
#' @noRd
dml_cust_geom <- function(path, w, h, split = FALSE, parts = NULL) {
  if (is.null(parts)) parts <- if (split) subpaths(path) else list(path)
  paths <- vapply(parts, function(p) {
    xml_tag("a:path", w = w, h = h, .children = dml_path_segments(p))
  }, character(1))
  xml_tag(
    "a:custGeom",
    .children = c(
      "<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>",
      xml_tag("a:rect", l = "0", t = "0", r = "r", b = "b"),
      xml_tag("a:pathLst", .children = paths)
    )
  )
}

# A path's segments split where each moveTo starts a sub-path.
subpaths <- function(path) {
  run <- cumsum(path$cmd == "M")
  if (length(unique(run)) < 2L) return(list(path))
  unname(split(path, run))
}

# The segment markup of one a:path.
dml_path_segments <- function(path) {
  # Each command's markup is made only from the rows that use it: the other
  # rows hold NA in those columns, which no number may be written from.
  forms <- list(
    M = function(p) paste0("<a:moveTo>", dml_pts(p$x, p$y), "</a:moveTo>"),
    L = function(p) paste0("<a:lnTo>", dml_pts(p$x, p$y), "</a:lnTo>"),
    C = function(p) paste0("<a:cubicBezTo>", dml_pts(p$x1, p$y1), dml_pts(p$x2, p$y2),
                           dml_pts(p$x, p$y), "</a:cubicBezTo>"),
    Z = function(p) rep("<a:close/>", nrow(p))
  )
  segs <- character(nrow(path))
  for (cmd in names(forms)) {
    rows <- path$cmd == cmd
    segs[rows] <- forms[[cmd]](path[rows, ])
  }
  segs
}

# ---- paint ---------------------------------------------------------------------

#' a:srgbClr, with a:alpha below 1
#' @noRd
dml_srgb <- function(hex, alpha = 1) {
  a <- if (!is.na(alpha) && alpha < 1) xml_tag("a:alpha", val = alpha * 100000)
  xml_tag("a:srgbClr", val = hex, .children = a)
}

#' a:solidFill (with a:alpha below 1) or a:noFill
#' @param hex "RRGGBB" or NA for none.
#' @noRd
dml_fill <- function(hex, alpha = 1) {
  if (is.na(hex)) return(xml_tag("a:noFill"))
  xml_tag("a:solidFill", .children = dml_srgb(hex, alpha))
}

#' a:gradFill
#'
#' @param stops A data frame of pos (0-100000), color ("RRGGBB") and alpha.
#' @param ang For a linear gradient, its angle in 60000ths of a degree
#'   clockwise; NULL for a radial one.
#' @param fill_to_rect For a radial gradient, its centre as insets c(l, t,
#'   r, b) from the box's sides, in 1000ths of a percent.
#' @noRd
dml_grad_fill <- function(stops, ang = NULL, fill_to_rect = NULL) {
  gs <- purrr::pmap_chr(list(stops$pos, stops$color, stops$alpha), function(pos, color, alpha) {
    xml_tag("a:gs", pos = pos, .children = dml_srgb(color, alpha))
  })
  shade <- if (!is.null(ang)) {
    xml_tag("a:lin", ang = ang, scaled = FALSE)
  } else {
    xml_tag("a:path", path = "circle", .children = xml_tag(
      "a:fillToRect", l = fill_to_rect[[1]], t = fill_to_rect[[2]], r = fill_to_rect[[3]],
      b = fill_to_rect[[4]]))
  }
  xml_tag("a:gradFill", rotWithShape = TRUE,
          .children = c(xml_tag("a:gsLst", .children = gs), shade))
}

#' a:pattFill of preset `prst` in colour `hex`, over the colour `bg` or, when
#' that is NA, over nothing: the schema needs no a:bgClr, but Word reads one,
#' so it is a white of alpha 0
#' @noRd
dml_patt_fill <- function(prst, hex, alpha = 1, bg = NA_character_) {
  xml_tag("a:pattFill", prst = prst, .children = c(
    xml_tag("a:fgClr", .children = dml_srgb(hex, alpha)),
    xml_tag("a:bgClr", .children = if (is.na(bg)) dml_srgb("FFFFFF", 0) else dml_srgb(bg))
  ))
}

#' a:ln: width in EMU, paint, dash, cap, join, line ends
#'
#' @param paint The line's fill element (dml_fill(), dml_grad_fill()), or
#'   NULL for no line.
#' @param dash A tibble of `d` and `sp` (100000ths of the line width), one
#'   row per dash and gap, written as a:custDash; NULL for solid.
#' @param cap "butt" (Word's own, written as nothing), "round" or "square".
#' @param join "miter", "round" or "bevel"; a miter takes `miter_limit`.
#' @param head,tail Line-end types; "none" writes no end.
#' @param head_size,tail_size Each end's size classes c(w, len), "sm" |
#'   "med" | "lg".
#' @noRd
dml_ln <- function(width, paint, dash = NULL, cap = "butt", join = "miter",
                   miter_limit = 4, head = "none", tail = "none",
                   head_size = c(w = "med", len = "med"),
                   tail_size = c(w = "med", len = "med")) {
  if (is.null(paint)) return(xml_tag("a:ln", .children = xml_tag("a:noFill")))
  line_end <- function(tag, type, size) {
    if (!identical(type, "none")) xml_tag(tag, type = type, w = size[["w"]], len = size[["len"]])
  }
  cap_attr <- c(round = "rnd", square = "sq")[cap]
  xml_tag("a:ln", w = width, cap = unname(cap_attr), .children = c(
    paint,
    if (!is.null(dash) && nrow(dash) > 0L) {
      xml_tag("a:custDash", .children = purrr::map2_chr(dash$d, dash$sp, function(d, sp) {
        xml_tag("a:ds", d = d, sp = sp)
      }))
    },
    switch(join,
           round = xml_tag("a:round"),
           bevel = xml_tag("a:bevel"),
           xml_tag("a:miter", lim = round(miter_limit * 100000))),
    line_end("a:headEnd", head, head_size),
    line_end("a:tailEnd", tail, tail_size)
  ))
}

# ---- shapes and groups -----------------------------------------------------------

# Non-visual properties by role: closed shapes, connectors (lines and open
# paths), free text boxes.
.nv_props <- list(
  shape = function() xml_tag("wps:cNvSpPr", .children = xml_tag("a:spLocks", noChangeArrowheads = TRUE)),
  connector = function() xml_tag("wps:cNvCnPr"),
  text_box = function() xml_tag("wps:cNvSpPr", txBox = TRUE)
)

.body_anchors <- c(top = "t", center = "ctr", bottom = "b")

#' wps:bodyPr for a text body: insets in EMU c(l, t, r, b), the vertical
#' anchor for the scene's `valign` ("top", "center", "bottom"), and never
#' an autofit
#'
#' @param wrap TRUE: Word keeps the shape's size and wraps the text at its
#'   text rectangle. FALSE: Word sizes the box to the text (a free text box,
#'   or a label as wide as its box).
#' @noRd
dml_body_pr <- function(insets = c(0, 0, 0, 0), valign = "center", wrap = FALSE) {
  xml_tag("wps:bodyPr", wrap = if (isTRUE(wrap)) "square" else "none",
          lIns = insets[[1]], tIns = insets[[2]],
          rIns = insets[[3]], bIns = insets[[4]], anchor = .body_anchors[[valign]],
          .children = xml_tag("a:noAutofit"))
}

#' One wps:wsp
#'
#' @param name The shape's name (cNvPr).
#' @param role "shape", "connector" or "text_box".
#' @param sp_pr Children of wps:spPr: xfrm, geometry, fill, line.
#' @param txbx A wps:txbx element, or NULL.
#' @param body_pr A wps:bodyPr element (required by the schema, so a shape
#'   without text gets an empty one).
#' @param link The relationship id of the shape's hyperlink, or NULL.
#' @noRd
dml_wsp <- function(name, role, sp_pr, txbx = NULL, body_pr = xml_tag("wps:bodyPr"),
                    link = NULL) {
  xml_tag("wps:wsp", .children = c(
    xml_tag("wps:cNvPr", id = dml_id(), name = name, .children = dml_hlink(link)),
    .nv_props[[role]](),
    xml_tag("wps:spPr", .children = sp_pr),
    txbx,
    body_pr
  ))
}

#' The a:hlinkClick of a shape or picture whose click follows relationship
#' `link`; nothing for NULL
#' @noRd
dml_hlink <- function(link) if (!is.null(link)) xml_tag("a:hlinkClick", "r:id" = link)

#' One pic:pic: a picture stretched over its box
#'
#' @param xfrm Its a:xfrm.
#' @param embed The relationship id of its image part. r:embed is a:blip's
#'   first attribute: officer looks for `<a:blip r:embed="` when it adds the
#'   image parts of a document.
#' @param link The relationship id of its hyperlink, or NULL.
#' @noRd
dml_pic <- function(name, xfrm, embed, link = NULL) {
  xml_tag("pic:pic", .children = c(
    xml_tag("pic:nvPicPr", .children = c(
      xml_tag("pic:cNvPr", id = dml_id(), name = name, .children = dml_hlink(link)),
      xml_tag("pic:cNvPicPr", .children = xml_tag("a:picLocks", noChangeAspect = TRUE))
    )),
    xml_tag("pic:blipFill", .children = c(
      xml_tag("a:blip", "r:embed" = embed),
      xml_tag("a:stretch", .children = xml_tag("a:fillRect"))
    )),
    xml_tag("pic:spPr", .children = c(xfrm, dml_prst_geom("rect")))
  ))
}

#' A nested group (wpg:grpSp, with its cNvPr) of `children` markup
#' @noRd
dml_grp <- function(name, x, y, w, h, children) {
  xml_tag("wpg:grpSp", .children = c(
    xml_tag("wpg:cNvPr", id = dml_id(), name = name),
    xml_tag("wpg:cNvGrpSpPr"),
    xml_tag("wpg:grpSpPr", .children = dml_xfrm(x, y, w, h, child = TRUE)),
    children
  ))
}

#' The root group (wpg:wgp, no cNvPr) of size w x h EMU
#'
#' Its first child is an invisible rectangle (`mermaid:frame`) over the whole
#' child space. Word places a text body that does not wrap, and sometimes a
#' whole drawing, from the union of the group's children rather than from the
#' group's declared child space; with a child that covers the child space the
#' two are one, so that nothing is displaced by the diagram's padding.
#' @noRd
dml_root_group <- function(w, h, children) {
  xml_tag("wpg:wgp", .children = c(
    xml_tag("wpg:cNvGrpSpPr"),
    xml_tag("wpg:grpSpPr", .children = dml_xfrm(0, 0, w, h, child = TRUE)),
    dml_frame(w, h),
    children
  ))
}

# The frame: a rectangle w x h EMU at the child space's origin, with no fill,
# no line and no text.
dml_frame <- function(w, h) {
  dml_wsp("mermaid:frame", "shape",
          c(dml_xfrm(0, 0, w, h), dml_prst_geom("rect"), dml_fill(NA_character_), dml_ln(0, NULL)))
}

# ---- the in-line drawing and its paragraph -------------------------------------

#' The run holding an in-line drawing of `group`
#'
#' In line with the text (wp:inline), the drawing takes its own place in the
#' flow and can never overlap other paragraphs or another diagram.
#' @param descr,title The docPr alt text and title; NULL leaves one out.
#' @noRd
dml_inline <- function(w, h, group, descr = "", title = NULL) {
  inline <- xml_tag(
    "wp:inline", distT = 0, distB = 0, distL = 0, distR = 0,
    .children = c(
      xml_tag("wp:extent", cx = w, cy = h),
      xml_tag("wp:effectExtent", l = 0, t = 0, r = 0, b = 0),
      xml_tag("wp:docPr", id = dml_id(), name = "mermaid:diagram", descr = descr,
              title = title),
      xml_tag("wp:cNvGraphicFramePr"),
      xml_tag("a:graphic", .children = xml_tag(
        "a:graphicData",
        uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
        .children = group
      ))
    )
  )
  xml_tag("w:r", .children = c(
    xml_tag("w:rPr", .children = xml_tag("w:noProof")),
    xml_tag("mc:AlternateContent", .children = c(
      xml_tag("mc:Choice", Requires = "wpg",
              .children = xml_tag("w:drawing", .children = inline)),
      xml_tag("mc:Fallback")
    ))
  ))
}

#' w:pPr with single line spacing and no space around, optional zero
#' indents, and the alignment
#'
#' Pinning these stops a template's Normal style (space after, exact or 1.5
#' line spacing) from clipping a drawing or overflowing a label.
#' @param line_twips NA for single spacing; else an exact line height in
#'   twips (a text row's pitch).
#' @param indent The c(left, right) indent in twips.
#' @noRd
dml_ppr <- function(align, indents = TRUE, line_twips = NA_real_, indent = c(0, 0)) {
  exact <- !is.na(line_twips)
  xml_tag("w:pPr", .children = c(
    xml_tag("w:spacing", "w:before" = 0, "w:after" = 0,
            "w:line" = if (exact) line_twips else 240,
            "w:lineRule" = if (exact) "exact" else "auto"),
    if (indents) xml_tag("w:ind", "w:left" = indent[[1]], "w:right" = indent[[2]], "w:firstLine" = 0),
    xml_tag("w:jc", "w:val" = align)
  ))
}

#' One w:p of `content`; `namespaces = TRUE` declares the drawing namespaces
#' on it (the holder paragraph is inserted into the document on its own), and
#' the equations' too when `math` is TRUE
#' @noRd
dml_paragraph <- function(align, content, indents = TRUE, namespaces = FALSE,
                          line_twips = NA_real_, indent = c(0, 0), math = FALSE) {
  ns <- if (namespaces) as.list(c(.dml_namespaces, if (math) .math_namespace)) else list()
  rlang::exec(xml_tag, "w:p", !!!ns,
              .children = c(dml_ppr(align, indents, line_twips, indent), content))
}
