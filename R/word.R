# R/word.R
# The public wrappers: render, build the scene, build the DrawingML, and lay
# the diagram out on the page (orientation, margins, its own section).

#' Convert a Mermaid diagram to editable Word shapes
#'
#' Renders the diagram in a headless browser with Mermaid itself, then turns
#' what the browser drew into DrawingML: one in-line drawing of grouped,
#' editable Word shapes. Every Mermaid diagram type is converted. Colours,
#' line widths, dashes and fonts are the ones the browser computed, so
#' themes, `classDef`, `style` and `linkStyle` are honoured; labels sit
#' inside their shapes with Mermaid's own line breaks.
#'
#' Requires Node.js and the package's Node.js dependencies. Run
#' [setup_mermaid2drawml()] once after installation.
#'
#' @param mermaid_code Mermaid source: a character vector, whose lines are
#'   joined with newlines into one diagram; or a list of such vectors, which
#'   are rendered in one run of the browser (much faster than one call each)
#'   and give a list of diagrams.
#' @param start_id Integer. Id of the drawing; its shapes take the following
#'   ids. Increment between diagrams in the same document to avoid id
#'   collisions (see [body_add_mermaid()], which picks a free one
#'   automatically). For a list, the first diagram's id; each next diagram
#'   starts at the previous one's `next_id`. Default `1L`.
#' @param orientation Page orientation for the output document: `"portrait"`,
#'   `"landscape"`, or `"auto"` (default). Auto chooses landscape only when the
#'   diagram is wider than `auto_aspect` (width/height) **and** would not fit
#'   the portrait content width at the size it is drawn (its width at 96 px
#'   per inch, times `max_scale`). A small wide diagram therefore stays
#'   portrait. With `page_width_in` or `page_height_in` given there is
#'   nothing to decide: auto is portrait, fitted to that space.
#' @param auto_aspect Numeric. Aspect-ratio threshold used when
#'   `orientation = "auto"`. Diagrams wider than this ratio are landscape.
#'   Default `1.3`.
#' @param page_margins_in Page margins in inches. Controls how much of the
#'   physical page is available for the diagram. Can be:
#'   \itemize{
#'     \item `NULL` (default): use built-in defaults (1" margins, A4).
#'     \item A single number: the same margin on all four sides.
#'     \item A named numeric vector with any subset of `top`, `bottom`, `left`,
#'       `right`; unspecified sides default to `1`.
#'   }
#'   The content area is computed from an A4 page (8.27" x 11.69" portrait,
#'   11.69" x 8.27" landscape) minus the supplied margins. For other sizes
#'   give `page_width_in` / `page_height_in`.
#' @param mermaid_config `NULL`, or a named list of Mermaid configuration,
#'   for example `list(theme = "forest")`; see [render_mermaid()].
#' @param max_scale Numeric. Largest size, as a multiple of Mermaid's own:
#'   the default `1` never enlarges a small diagram; `Inf` fills the page.
#' @param page_width_in,page_height_in Numeric or `NULL`. The space, in
#'   inches, the diagram may fill. `NULL` (default): the content area of the
#'   page the orientation and margins give.
#' @param ... Other arguments passed to [build_diagram_xml()]: `font_scale`,
#'   `word_font_family`, `align`, `min_stroke_pt`, `alt_text`, `links`,
#'   `embed_images`.
#' @inheritParams render_mermaid
#' @return A `mermaid_word_diagram` object with fields:
#'   - `xml`: DrawingML XML string ready for [officer::body_add_xml()]
#'   - `scene`: what was drawn, one row per Word shape or group
#'     (`scene$items`)
#'   - `type`: the Mermaid diagram type
#'   - `start_id`, `next_id`: the drawing's id and the next free id, for
#'     chaining diagrams
#'   - `orientation`: resolved orientation (`"portrait"` or `"landscape"`)
#'   - `margins`: normalised margin list, or `NULL` if `page_margins_in` was
#'     not supplied
#'   - `links`, `images`: the hyperlinks and pictures the XML refers to by
#'     placeholder ids (see [build_diagram_xml()]). When either has rows the
#'     XML alone is not complete: [body_add_mermaid()] adds them to the
#'     document; to insert the XML yourself, do what the Details of
#'     [build_diagram_xml()] describe, or use `links = "field"` and
#'     `embed_images = FALSE`.
#'
#'   For a list of sources, a list of these, in order; a diagram that could
#'   not be rendered holds its error condition instead (see
#'   [render_mermaid()]) and uses no ids.
#' @examples
#' \dontrun{
#' d <- mermaid_to_word("flowchart TB\n  A[Start] --> B[End]")
#' print(d)
#' ds <- mermaid_to_word(list("pie\n  \"a\" : 1", "flowchart LR\n  A --> B"))
#' }
#' @export
mermaid_to_word <- function(mermaid_code, start_id = 1L, timeout = 120L,
                            orientation = c("auto", "portrait", "landscape"),
                            auto_aspect = 1.3,
                            page_margins_in = NULL,
                            mermaid_config = NULL,
                            max_scale = 1,
                            page_width_in = NULL,
                            page_height_in = NULL,
                            ...) {
  layout <- list(
    orientation = match.arg(orientation), auto_aspect = auto_aspect,
    margins = .normalise_margins(page_margins_in), max_scale = max_scale,
    page_width_in = page_width_in, page_height_in = page_height_in
  )
  extra_args <- list(...)
  if (!is.list(mermaid_code)) {
    render <- render_mermaid(mermaid_code, timeout = timeout, config = mermaid_config)
    return(word_diagram(render, as.integer(start_id), layout, extra_args))
  }
  renders <- render_mermaid(mermaid_code, timeout = timeout, config = mermaid_config)
  # Each diagram's ids follow the previous one's; a failed one uses none.
  steps <- purrr::accumulate(renders, function(prev, render) {
    if (inherits(render, "error")) return(list(next_id = prev$next_id, value = render))
    d <- word_diagram(render, prev$next_id, layout, extra_args)
    list(next_id = d$next_id, value = d)
  }, .init = list(next_id = as.integer(start_id)))
  purrr::map(steps[-1L], "value")
}

#' One rendered diagram as a `mermaid_word_diagram`
#' @param layout list(orientation, auto_aspect, margins, max_scale,
#'   page_width_in, page_height_in), as `mermaid_to_word()` takes them.
#' @param extra_args Further arguments for build_diagram_xml().
#' @noRd
word_diagram <- function(render, start_id, layout, extra_args) {
  # Whether a label fits its shape depends on the font Word will set it in.
  slack <- text_slack(extra_args[["word_font_family"]], extra_args[["font_scale"]] %||% 1)
  scene <- build_scene(render, text_slack = slack)
  orientation <- .layout_orientation(layout, scene$viewbox)
  size <- .content_size(orientation, layout$margins)
  args <- c(list(page_width_in = layout$page_width_in %||% size[["width"]],
                 page_height_in = layout$page_height_in %||% size[["height"]],
                 max_scale = layout$max_scale),
            extra_args)
  result <- rlang::exec(build_diagram_xml, scene, start_id = start_id, !!!args)
  structure(
    list(xml = result$xml, scene = scene, type = scene$type,
         start_id = start_id, next_id = result$next_id,
         orientation = orientation, margins = layout$margins,
         links = result$links, images = result$images),
    class = "mermaid_word_diagram"
  )
}

# The orientation a diagram is laid out in. "auto" compares the diagram, at
# the max_scale it will be drawn with, against the portrait page it would
# otherwise get; a page size given explicitly is the space there is, so it
# leaves nothing to decide.
.layout_orientation <- function(layout, viewbox) {
  explicit <- !is.null(layout$page_width_in) || !is.null(layout$page_height_in)
  if (layout$orientation == "auto" && explicit) return("portrait")
  .resolve_orientation(
    layout$orientation,
    width_px = viewbox[[3]], height_px = viewbox[[4]],
    auto_aspect = layout$auto_aspect, max_scale = layout$max_scale,
    portrait_width_in = .content_size("portrait", layout$margins)[["width"]]
  )
}

#' Add a Mermaid diagram to a Word document
#'
#' A convenience wrapper around [mermaid_to_word()] that renders a Mermaid
#' diagram, or a list of them, and inserts it into an `rdocx` document
#' object as editable shapes.
#'
#' When the resolved orientation is landscape, or when `page_margins_in` is
#' supplied, the diagram gets its own section. Anything already in the document
#' is first closed in a section that keeps the document's existing layout, so
#' earlier pages are not reformatted; the diagram then follows, and a section
#' break carrying its page size and margins ends it. No leading break is added
#' when the diagram is the first thing in the document. A portrait diagram with
#' default margins adds no section properties.
#'
#' @param doc An `rdocx` object from [officer::read_docx()].
#' @param mermaid_code Mermaid source: a character vector, whose lines are
#'   joined with newlines into one diagram; or a list of such vectors, which
#'   are rendered in one run of the browser and added in order, each as a
#'   single call would add it (its own section when it needs one, shape ids
#'   following on). If any diagram of a list fails to render, the call stops
#'   with that diagram's error, naming its position, and adds nothing.
#' @inheritParams mermaid_to_word
#' @param start_id Integer. Id of the drawing. Default `NULL`, meaning one more
#'   than the largest id already used by a `wp:docPr` or any `cNvPr` in the
#'   document body (1 for an empty document), so repeated calls on one document
#'   never produce duplicate ids. An explicit value is used as given. For a
#'   list, the first diagram's id.
#' @param ... Other arguments passed to [build_diagram_xml()]: `font_scale`,
#'   `word_font_family`, `align`, `min_stroke_pt`, `alt_text`, `links`,
#'   `embed_images`. The drawing is placed in line with the text, in its own
#'   paragraph. Its pictures and click links are added to the document, so
#'   the saved file is complete.
#' @return The modified `rdocx` object (invisibly).
#' @examples
#' \dontrun{
#' library(officer)
#' # Auto orientation, narrow margins
#' doc <- read_docx() |>
#'   body_add_mermaid("flowchart LR\n  A[Start] --> B[End]",
#'                    page_margins_in = 0.5)
#' print(doc, target = "output.docx")
#' }
#' @export
body_add_mermaid <- function(doc, mermaid_code, start_id = NULL,
                             timeout = 120L,
                             orientation = c("auto", "portrait", "landscape"),
                             auto_aspect = 1.3,
                             page_margins_in = NULL,
                             mermaid_config = NULL,
                             max_scale = 1,
                             page_width_in = NULL,
                             page_height_in = NULL,
                             ...) {
  if (is.list(mermaid_code) && length(mermaid_code) == 0L) {
    cli::cli_abort("{.arg mermaid_code} must hold at least one diagram, not an empty list.",
                   class = "mermaid2drawml_bad_input")
  }
  orientation <- match.arg(orientation)
  start_id <- start_id %||% .next_free_shape_id(doc)
  diagrams <- mermaid_to_word(mermaid_code,
                              start_id = as.integer(start_id),
                              timeout = timeout,
                              orientation = orientation,
                              auto_aspect = auto_aspect,
                              page_margins_in = page_margins_in,
                              mermaid_config = mermaid_config,
                              max_scale = max_scale,
                              page_width_in = page_width_in,
                              page_height_in = page_height_in,
                              ...)
  if (!is.list(mermaid_code)) diagrams <- list(diagrams)
  # Nothing is added unless every diagram rendered.
  stop_on_failed_diagram(diagrams)
  invisible(purrr::reduce(diagrams, add_diagram, .init = doc))
}

#' Stop with the error of the first diagram of a list that failed, naming
#' its position
#' @noRd
stop_on_failed_diagram <- function(diagrams, call = rlang::caller_env()) {
  failed <- purrr::detect_index(diagrams, function(d) inherits(d, "error"))
  if (failed == 0L) return(invisible(NULL))
  err <- diagrams[[failed]]
  n <- length(diagrams)
  # The diagram's own classes and fields (`mermaid_message`, `timeout`), so
  # that a caller can still tell a syntax error from a timeout and read why.
  own <- setdiff(class(err), c("rlang_error", "error", "condition"))
  plain <- c("message", "call", "trace", "parent", "body", "rlang", "use_cli_format")
  fields <- unclass(err)[setdiff(names(err), plain)]
  rlang::inject(cli::cli_abort(
    c("Could not render diagram {failed} of {n}.", x = "{conditionMessage(err)}"),
    class = own, call = call, !!!fields
  ))
}

#' Add one rendered diagram to a document: in a section of its own when it
#' is landscape or has margins of its own
#' @noRd
add_diagram <- function(doc, diagram) {
  needs_section <- diagram$orientation == "landscape" || !is.null(diagram$margins)

  # A section's properties sit at its end, so a diagram with its own layout
  # needs the content before it closed off first; otherwise Word would apply
  # the diagram's page size and margins to those earlier pages as well.
  if (needs_section && .has_body_content(doc)) {
    doc <- officer::body_end_section_continuous(doc)
  }

  doc <- officer::body_add_xml(doc, with_package_parts(doc, diagram))

  if (needs_section) {
    doc <- officer::body_end_block_section(
      doc, officer::block_section(.diagram_section(diagram)))
  }
  doc
}

#' @export
format.mermaid_word_diagram <- function(x, ...) {
  n_shapes <- sum(x$scene$items$kind != "group")
  last_id <- x$next_id - 1L
  margins <- if (!is.null(x$margins)) {
    m <- x$margins
    cli::format_inline("Margins (in): top {m$top}, bottom {m$bottom}, left {m$left}, right {m$right}")
  }
  c(
    cli::format_inline("{.cls mermaid_word_diagram}: {x$type}"),
    cli::format_inline("Shapes: {n_shapes}"),
    cli::format_inline("Shape ids: {x$start_id} to {last_id}"),
    cli::format_inline("Orientation: {x$orientation}"),
    margins
  )
}

#' @export
print.mermaid_word_diagram <- function(x, ...) {
  cli::cat_line(format(x, ...))
  invisible(x)
}

# ── Internal helpers ──────────────────────────────────────────────────────────

#' One more than the largest shape id used in a document body
#'
#' Looks at `wp:docPr` and any `*:cNvPr` ids, so a diagram added next can use
#' ids that clash with nothing already there.
#' @param doc An `rdocx` object.
#' @return An integer; 1 when the body holds no ids.
#' @noRd
.next_free_shape_id <- function(doc) {
  ids <- xml2::xml_attr(
    xml2::xml_find_all(officer::docx_body_xml(doc),
                       "//*[local-name()='docPr' or local-name()='cNvPr']"),
    "id")
  ids <- suppressWarnings(as.integer(ids))
  ids <- ids[!is.na(ids)]
  if (length(ids) == 0L) 1L else max(ids) + 1L
}

# ---- pictures and links in the document package ---------------------------------
#
# A drawing's XML refers to its pictures and click links by placeholder ids
# (build_diagram_xml()). These functions give each its part or relationship
# in the document, the way officer's own functions do: a picture's r:embed
# becomes the path of a PNG file, which officer copies into word/media and
# registers when the document is saved (as for body_add_img()); a link is
# added to the body's relationships (officer::docx_body_relationship()),
# because officer resolves only w:hyperlink links by itself, not a shape's
# a:hlinkClick.

.rel_type_hyperlink <- "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"

#' A diagram's XML with every placeholder replaced by what `doc` knows it as
#' @noRd
with_package_parts <- function(doc, diagram) {
  images <- diagram$images
  links <- diagram$links
  xml <- replace_placeholders(diagram$xml, images$rel_id, picture_files(images$bytes))
  replace_placeholders(xml, links$rel_id, link_relationships(doc, links$url))
}

#' Every `"placeholder"` attribute value in `xml` replaced by its value in
#' `to`; the quotes make a placeholder never match the start of a longer one
#' @noRd
replace_placeholders <- function(xml, from, to) {
  purrr::reduce2(from, to, function(acc, f, t) {
    gsub(paste0("\"", f, "\""), paste0("\"", attr_escape(t), "\""), acc, fixed = TRUE)
  }, .init = xml)
}

#' Each picture as a PNG file, its path
#'
#' The files stay until the R session ends: officer reads them when the
#' document is saved, which may be long after this call.
#' @noRd
picture_files <- function(bytes) {
  purrr::map_chr(bytes, function(b) {
    path <- tempfile("mermaid2drawml-", fileext = ".png")
    writeBin(b, path)
    path
  })
}

#' The relationship id of an external hyperlink to each URL in the body of
#' `doc`, added to it where it has none
#'
#' Relies on the relationship object officer::docx_body_relationship()
#' returns having `get_data()`, `get_next_id()` and `add()` (officer 0.6 to
#' 0.7); it changes `doc` in place, as officer's own body_add_*() do.
#' @noRd
link_relationships <- function(doc, urls) {
  if (length(urls) == 0L) return(character())
  rel <- officer::docx_body_relationship(doc)
  if (!all(c("get_data", "get_next_id", "add") %in% names(rel))) {
    cli::cli_abort(
      c("Cannot add hyperlinks to this document: officer's relationship object has changed.",
        i = "Use {.code links = \"field\"}, which needs no relationship."),
      class = "mermaid2drawml_officer_api")
  }
  purrr::map_chr(urls, function(url) hyperlink_rel_id(rel, url))
}

hyperlink_rel_id <- function(rel, url) {
  known <- rel$get_data()
  hit <- known$id[known$target %in% url & known$type %in% .rel_type_hyperlink]
  if (length(hit) > 0L) return(hit[[1]])
  if (url %in% known$target) {
    # officer adds no second relationship to a target it already has.
    cli::cli_abort("The document already has a relationship to {.url {url}} that is not a hyperlink.",
                   class = "mermaid2drawml_officer_api")
  }
  id <- sprintf("rId%.0f", rel$get_next_id())
  rel$add(id = id, type = .rel_type_hyperlink, target = url, target_mode = "External")
  id
}

#' Does the document body hold anything besides its final section properties?
#' @param doc An `rdocx` object.
#' @return A logical scalar.
#' @noRd
.has_body_content <- function(doc) {
  kids <- xml2::xml_find_all(
    officer::docx_body_xml(doc),
    "/*/*[local-name()='body']/*[not(local-name()='sectPr')]")
  length(kids) > 0L
}

#' Section properties for the page a diagram sits on
#' @param diagram A `mermaid_word_diagram`.
#' @return An officer `prop_section`.
#' @noRd
.diagram_section <- function(diagram) {
  dims <- .page_dims(diagram$orientation)
  args <- list(
    page_size = officer::page_size(orient = diagram$orientation,
                                   width = dims[["width"]],
                                   height = dims[["height"]]),
    type = "continuous")
  m <- diagram$margins
  if (!is.null(m)) {
    args$page_margins <- officer::page_mar(
      top = m$top, bottom = m$bottom, left = m$left, right = m$right)
  }
  do.call(officer::prop_section, args)
}

# The page a diagram is laid out on: A4, its sides in inches, and the
# margins of a side not given (inches). build_diagram_xml()'s default page
# size is this page's portrait content area, written out for its usage line.
.a4_in <- c(short = 8.27, long = 11.69)
.margin_sides <- c("top", "bottom", "left", "right")
.default_margins_in <- as.list(stats::setNames(rep(1, 4L), .margin_sides))

#' A4 page size in inches
#' @param orientation `"portrait"` or `"landscape"`.
#' @return Named numeric `c(width, height)`.
#' @noRd
.page_dims <- function(orientation) {
  if (identical(orientation, "landscape")) {
    c(width = .a4_in[["long"]], height = .a4_in[["short"]])
  } else {
    c(width = .a4_in[["short"]], height = .a4_in[["long"]])
  }
}

#' Content area of a page: its size minus the margins
#' @param orientation `"portrait"` or `"landscape"`.
#' @param margins Output of `.normalise_margins()`; `NULL` means 1 inch on
#'   every side.
#' @return Named numeric `c(width, height)` in inches.
#' @noRd
.content_size <- function(orientation, margins) {
  m <- margins %||% .default_margins_in
  dims <- .page_dims(orientation)
  size <- c(width  = dims[["width"]]  - m$left - m$right,
            height = dims[["height"]] - m$top  - m$bottom)
  if (any(size <= 0)) {
    cli::cli_abort(
      c("The page margins leave no room for content on a {orientation} page.",
        "i" = "Content area would be {round(size[['width']], 2)} x {round(size[['height']], 2)} inches."),
      class = "mermaid2drawml_bad_margins")
  }
  size
}

#' Choose portrait or landscape for a diagram
#'
#' `"auto"` picks landscape only when the diagram is both wide (aspect above
#' `auto_aspect`) and would not fit the portrait content width at its drawn
#' scale; a small wide diagram gains nothing from a landscape page.
#' @param orientation `"portrait"`, `"landscape"` or `"auto"`.
#' @param width_px,height_px Diagram size in CSS pixels (96 per inch).
#' @param auto_aspect Width/height ratio above which a diagram counts as wide.
#' @param max_scale The largest enlargement the diagram is drawn at.
#' @param portrait_width_in Content width of a portrait page, in inches.
#' @return `"portrait"` or `"landscape"`.
#' @noRd
.resolve_orientation <- function(orientation, width_px, height_px,
                                 auto_aspect = 1.3, max_scale = 1,
                                 portrait_width_in) {
  if (orientation != "auto") return(orientation)
  if (is.na(height_px) || height_px <= 0) return("portrait")
  wide <- width_px / height_px > auto_aspect
  too_wide_for_portrait <- width_px / .px_per_inch * max_scale > portrait_width_in
  if (isTRUE(wide && too_wide_for_portrait)) "landscape" else "portrait"
}

#' Normalise the page_margins_in argument to a named list of four sides
#' @param page_margins_in `NULL`, a single number, or a named numeric vector
#'   or list using any of `top`, `bottom`, `left`, `right`.
#' @return `NULL`, or a list with `top`, `bottom`, `left`, `right` in that
#'   order; missing sides are 1.
#' @noRd
.normalise_margins <- function(page_margins_in) {
  if (is.null(page_margins_in)) return(NULL)

  sides <- .margin_sides
  bad <- function(msg) {
    cli::cli_abort(msg, class = "mermaid2drawml_bad_margins", call = NULL)
  }

  values <- unlist(page_margins_in)
  if (!is.numeric(values)) {
    bad("{.arg page_margins_in} must be numeric, not {.cls {class(page_margins_in)}}.")
  }
  nms <- names(page_margins_in)
  if (is.null(nms)) {
    if (length(values) != 1L) {
      bad("{.arg page_margins_in} must be one number or have names {.val {sides}}.")
    }
    nms <- rep("", length(values))
  }
  if (length(values) == 1L && !nzchar(nms)) {
    names(values) <- NULL
    nms <- sides
    values <- rep(values, 4L)
  } else {
    if (!all(nzchar(nms))) {
      bad("Every element of {.arg page_margins_in} must be named, or give a single number.")
    }
    unknown <- setdiff(nms, sides)
    if (length(unknown) > 0L) {
      bad("Unknown margin names {.val {unknown}}; use {.val {sides}}.")
    }
    if (anyDuplicated(nms) > 0L) {
      bad("Margin names must be unique; {.val {unique(nms[duplicated(nms)])}} repeated.")
    }
  }
  if (anyNA(values)) bad("{.arg page_margins_in} must not contain {.val {NA}}.")
  if (any(values < 0)) bad("{.arg page_margins_in} must not be negative.")

  given <- stats::setNames(as.list(unname(values)), nms)
  as.list(stats::setNames(vapply(sides, function(s) given[[s]] %||% .default_margins_in[[s]],
                                 numeric(1)),
                          sides))
}
