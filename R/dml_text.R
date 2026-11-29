# R/dml_text.R
# Text rows from the scene -> w:txbxContent. Mermaid's own rows become the
# paragraphs and the text is written exactly as the browser rendered it, so
# Word never re-wraps a label with different font metrics and no markdown or
# entity handling is needed here.

# Words of a font name that Word shows in capitals ("Trebuchet MS",
# "Segoe UI", "PT Sans", "Noto Sans SC").
.font_upper_words <- c("ms", "ui", "pt", "sc", "tc", "jp", "kr")

#' A font name as Word shows it
#'
#' The bridge reports names as the stylesheet wrote them, often lower case.
#' Words are title-cased, a few kept upper case; a name that already has an
#' upper-case letter is taken to be written as intended.
#' @param name Character vector.
#' @noRd
font_display_name <- function(name) {
  purrr::map_chr(name, function(n) {
    if (is.na(n) || grepl("[A-Z]", n)) return(n)
    words <- strsplit(n, " ", fixed = TRUE)[[1]]
    paste(ifelse(words %in% .font_upper_words, toupper(words), stringr::str_to_title(words)),
          collapse = " ")
  })
}

# The first family of a CSS font-family list, without its quotes.
first_family <- function(family) {
  gsub("^[\"']+|[\"']+$", "", trimws(sub(",.*$", "", family)))
}

#' The font of each run: the override, else the face the browser used, else
#' the first family the stylesheet asked for
#' @noRd
run_fonts <- function(runs, override = NULL) {
  if (!is.null(override)) return(rep(override, nrow(runs)))
  used <- !is.na(runs$font) & nzchar(runs$font)
  font_display_name(ifelse(used, runs$font, first_family(runs$family)))
}

#' w:sz for text of `size` px drawn at `scale` EMU per px
#'
#' Rounded to the nearest half point (a tie, to within a tolerance, rounds
#' down); at least 2, Word's smallest size. What the rounding changes of the
#' row's width is made up with character spacing (spacing_twips()).
#' @noRd
half_points <- function(size, scale, font_scale = 1) {
  pmax(2L, as.integer(ceiling(exact_half_points(size, scale, font_scale) - 0.5 - 1e-6)))
}

# The size a run would be written at if Word took any size, half points.
exact_half_points <- function(size, scale, font_scale = 1) {
  size * scale / .emu_per_half_pt * font_scale
}

#' One run. `alpha` below 1 adds Word 2010's text fill after the standard
#' properties, as the schema orders them; Word reads its w14:alpha as a
#' transparency, so it is (1 - alpha) * 100000. The plain w:color stays for
#' readers that know no w14.
#' @param spacing The gap the browser added between the run's characters, in
#'   twips (w:spacing); 0 writes none.
#' @noRd
run_xml <- function(t, bold, italic, underline, color, alpha, hp, font, spacing = 0) {
  rpr <- c(
    if (!is.na(font) && nzchar(font)) {
      xml_tag("w:rFonts", "w:ascii" = font, "w:hAnsi" = font, "w:eastAsia" = font,
              "w:cs" = font)
    },
    if (bold) xml_tag("w:b"),
    if (italic) xml_tag("w:i"),
    if (!is.na(color)) xml_tag("w:color", "w:val" = color),
    if (!is.na(spacing) && spacing != 0) xml_tag("w:spacing", "w:val" = spacing),
    # The browser kerns and Word does not unless told: unkerned, a label
    # comes out wider than it was measured and breaks. 2 half-points: kern
    # text of 1 pt and up, which is all of it.
    xml_tag("w:kern", "w:val" = 2),
    if (!is.na(hp)) c(xml_tag("w:sz", "w:val" = hp), xml_tag("w:szCs", "w:val" = hp)),
    # w:u comes after the sizes in the schema's sequence.
    if (underline) xml_tag("w:u", "w:val" = "single"),
    text_fill_xml(color, alpha)
  )
  xml_tag("w:r", .children = c(
    xml_tag("w:rPr", .children = rpr),
    xml_tag("w:t", "xml:space" = "preserve", .children = xml_escape(t))
  ))
}

text_fill_xml <- function(color, alpha) {
  if (is.na(color) || is.na(alpha) || alpha >= 1) return(NULL)
  xml_tag("w14:textFill", .children = xml_tag(
    "w14:solidFill", .children = xml_tag(
      "w14:srgbClr", "w14:val" = color,
      .children = xml_tag("w14:alpha", "w14:val" = (1 - alpha) * 100000))))
}

#' Runs wrapped in a Word HYPERLINK field: begin, the field code, separate,
#' the runs as its shown result, end
#'
#' A field needs no relationship in the document package, so XML with field
#' links is complete in itself. A quote in the URL is written \" as Word's
#' field syntax escapes it.
#' @noRd
field_link_runs <- function(runs_xml, url) {
  fld <- function(type) xml_tag("w:r", .children = xml_tag("w:fldChar", "w:fldCharType" = type))
  code <- sprintf(" HYPERLINK \"%s\" ", gsub("\"", "\\\\\"", url))
  instr <- xml_tag("w:r", .children = xml_tag("w:instrText", "xml:space" = "preserve",
                                               .children = xml_escape(code)))
  c(fld("begin"), instr, fld("separate"), runs_xml, fld("end"))
}

#' The character spacing of each run of a row, twips
#'
#' The sum of two parts, rounded once. The first is the row's `spacing`
#' column (px per gap): the change the browser made to fit a textLength. The
#' second makes up what rounding the size to a half point does to the row's
#' width: for a run of exact size e and written size r, the row's width
#' times (1 - r / e), shared over the row's gaps between characters (all its
#' runs together). A row whose width is not known, one of a single character,
#' and one that holds a formula get none of the second part.
#' @param runs The row's runs.
#' @param width The row's width, px, NA when unknown.
#' @noRd
spacing_twips <- function(runs, width, style) {
  px <- runs[["spacing"]] %||% rep(0, nrow(runs))
  browser_part <- px * twips_per_px(style)
  natural <- width - gap_spacing_px(runs$t, px)
  round(browser_part + width_fit_twips(runs, natural, style))
}

# What the browser's spacing added to a row's width, px: each run's spacing
# after each of its characters, except the row's last.
gap_spacing_px <- function(t, px) {
  if (length(px) == 0L) return(0)
  sum(px * nchar(t)) - px[[length(px)]]
}

# The spacing, twips per gap, that makes up for the font size being rounded
# to a half point: the row's width as the font sets it (`width`, px, without
# the browser's own spacing) times the share the rounding took.
width_fit_twips <- function(runs, width, style) {
  gaps <- sum(nchar(runs$t)) - 1L
  maths <- !all(is.na(runs[["math"]] %||% NA_character_))
  if (is.na(width) || gaps < 1L || maths) return(rep(0, nrow(runs)))
  exact <- exact_half_points(runs$size, style$scale, style$font_scale)
  written <- half_points(runs$size, style$scale, style$font_scale)
  width * twips_per_px(style) * (1 - written / exact) / gaps
}

# The width of row `i` of a text, px: NA when its box is not known.
row_width <- function(text, i) {
  box <- text$row_boxes[[i]]
  if (length(box) == 4L) box[[3]] else NA_real_
}

# Twips in a px of the diagram as written: 15 at natural size.
twips_per_px <- function(style) style$scale / .emu_per_twip * style$font_scale

#' One text row (a tibble of runs) as a paragraph
#' @param style list(scale, font_scale, font_family): how text is sized and
#'   which font overrides the bridge's.
#' @param line_twips The row's exact line height in twips, NA for single
#'   spacing.
#' @param indent The paragraph's c(left, right) indent in twips.
#' @param href A URL the row's runs link to as a field, or NULL.
#' @param width The row's width in the browser, px, NA when unknown.
#' @noRd
row_xml <- function(runs, line_twips, indent, align, style, href = NULL, width = NA_real_) {
  hp <- half_points(runs$size, style$scale, style$font_scale)
  maths <- runs[["math"]] %||% rep(NA_character_, nrow(runs))
  text_xml <- purrr::pmap_chr(
    list(runs$t, runs$bold, runs$italic, runs$underline, runs$color,
         runs$alpha %||% rep(1, nrow(runs)), hp, run_fonts(runs, style$font_family),
         spacing_twips(runs, width, style)),
    run_xml
  )
  # A formula is an m:oMath among the runs; one that is the whole row is an
  # m:oMathPara, a paragraph of its own.
  is_math <- !is.na(maths)
  runs_xml <- text_xml
  runs_xml[is_math] <- purrr::pmap_chr(
    list(maths[is_math], runs$color[is_math], hp[is_math]), equation_xml)
  if (length(maths) == 1L && !is.na(maths)) {
    return(dml_paragraph(align, math_para_xml(runs_xml, align),
                         line_twips = line_twips, indent = indent))
  }
  dml_paragraph(align, if (is.null(href)) runs_xml else field_link_runs(runs_xml, href),
                line_twips = line_twips, indent = indent)
}

#' The run properties of an equation: Cambria Math (the font Word draws
#' formulas in), then the label's colour and size
#' @noRd
equation_rpr <- function(color, hp) {
  xml_tag("w:rPr", .children = c(
    xml_tag("w:rFonts", "w:ascii" = "Cambria Math", "w:hAnsi" = "Cambria Math"),
    if (!is.na(color)) xml_tag("w:color", "w:val" = color),
    if (!is.na(hp)) c(xml_tag("w:sz", "w:val" = hp), xml_tag("w:szCs", "w:val" = hp))
  ))
}

# A formula as m:oMath (settle_math() has already set aside the ones that do not
# convert).
equation_xml <- function(mathml, color, hp) {
  mathml_to_omml(mathml, equation_rpr(color, hp))
}

# An m:oMath that is the whole paragraph, as m:oMathPara aligned like the text.
math_para_xml <- function(omath, align) {
  xml_tag("m:oMathPara", .children = c(
    xml_tag("m:oMathParaPr", .children = xml_tag("m:jc", "m:val" = align)), omath))
}

# The least indent, in twips, that is written: Word and the browser place a
# row to about this much.
.min_indent_twips <- 10

# Word pads an unwrapped text box by about 0.375 pt a side, in twips.
.unwrapped_pad_twips <- 7.5

#' The indents c(left, right) of each row of a text, twips, as a matrix with
#' a row per paragraph
#'
#' A centred text whose row boxes are known is indented to where the browser
#' drew each row (Mermaid wraps with `white-space: break-spaces`, so the
#' browser centres a wrapped line with its trailing space and Word centres
#' the words). In a wrapped body one side takes twice the row's offset from
#' the body's centre; in an unwrapped one both sides take the row's distance
#' from the body's edges, less Word's padding. A row also gets the room Word
#' adds after its last character, which is the spacing of its LAST run (a
#' widened space inside a row, or a spacing on its first run, moves nothing
#' at the row's end): on the right when squeezed, on the left when widened
#' and centred. A side under .min_indent_twips is 0.
#' @param body c(left, right), across, px: what Word centres the text in.
#' @param wrapped Whether the body wraps (`wrap` "square").
#' @noRd
text_indents <- function(text, body, wrapped, style) {
  n <- length(text$rows)
  per_px <- twips_per_px(style)
  centred <- identical(text$align, "center")
  placed <- if (centred && rows_known(text)) {
    boxes <- do.call(rbind, text$row_boxes)
    left <- boxes[, 1]
    right <- boxes[, 1] + boxes[, 3]
    if (wrapped) {
      d <- left + right - sum(body)
      cbind(ifelse(d > 0, round(abs(d) * per_px), 0), ifelse(d < 0, round(abs(d) * per_px), 0))
    } else {
      pad <- .unwrapped_pad_twips
      cbind(pmax(0, round((left - body[[1]]) * per_px - pad)),
            pmax(0, round((body[[2]] - right) * per_px - pad)))
    }
  } else matrix(0, n, 2L)
  v <- purrr::map_dbl(seq_len(n), function(i) {
    last <- utils::tail(spacing_twips(text$rows[[i]], row_width(text, i), style), 1L)
    if (length(last) == 0L) 0 else last
  })
  v[is.na(v)] <- 0
  total <- placed + cbind(if (centred) pmax(v, 0) else 0, pmax(-v, 0))
  total[total < .min_indent_twips] <- 0
  total
}

# Word's least exact line height, in twips.
.min_line_twips <- 20

#' The exact line height of each row of a text, twips: NA for the first row
#' (single spacing) and for a row whose bottom is not below the previous
#' row's (or not known); otherwise the distance from the previous row's
#' bottom
#'
#' Word's single spacing sets rows closer than Mermaid does (13.9 pt for
#' 12 pt Trebuchet against Mermaid's 18 pt), so each later row is placed at
#' Mermaid's pitch, scaled as the text is. Word sets a row at the bottom of
#' its exact line, so the pitch is taken between bottoms: rows of different
#' sizes (a large name over a small value) then sit where Mermaid put them.
#' @param row_boxes One c(x, y, w, h) per row (px), or NULL when unknown.
#' @noRd
row_pitches <- function(row_boxes, n, style) {
  bottoms <- if (length(row_boxes) == n) {
    vapply(row_boxes, function(b) if (length(b) == 4L) b[[2]] + b[[4]] else NA_real_,
           numeric(1))
  } else rep(NA_real_, n)
  gap <- c(NA_real_, diff(bottoms))[seq_len(n)]
  twips <- pmax(.min_line_twips, round(gap * style$scale / .emu_per_twip * style$font_scale))
  ifelse(!is.na(gap) & gap > 0, twips, NA_real_)
}

#' A scene text (see R/scene.R) as wps:txbx
#' @param body c(left, right), across, px: what Word centres the text in
#'   (text_indents()); NULL for the text's own box.
#' @param wrapped Whether the text body wraps (`wrap` "square").
#' @param href A URL every paragraph links to as a field, or NULL.
#' @noRd
dml_txbx <- function(text, style, body = NULL, wrapped = FALSE, href = NULL) {
  # Word clips a formula taller than its line, so a text holding one is set
  # at automatic line spacing, not Mermaid's pitch.
  pitch <- if (text_has_math(text)) rep(NA_real_, length(text$rows)) else
    row_pitches(text$row_boxes, length(text$rows), style)
  body <- body %||% c(text$box[[1]], text$box[[1]] + text$box[[3]])
  indents <- text_indents(text, body, wrapped, style)
  paras <- purrr::pmap_chr(
    list(text$rows, pitch, purrr::array_tree(indents, 1),
         width = purrr::map_dbl(seq_along(text$rows), function(i) row_width(text, i))), row_xml,
    align = text$align, style = style, href = href
  )
  xml_tag("wps:txbx", .children = xml_tag("w:txbxContent", .children = paras))
}

#' The size, in half-points, carried by the most characters of the diagram's
#' text; NA when it has none
#' @noRd
main_half_points <- function(items, scale, font_scale = 1) {
  rows <- purrr::list_flatten(purrr::map(purrr::compact(items$text), "rows"))
  runs <- purrr::list_rbind(rows)
  if (is.null(runs) || nrow(runs) == 0L) return(NA_integer_)
  chars <- tapply(nchar(runs$t), half_points(runs$size, scale, font_scale), sum)
  if (length(chars) == 0L) return(NA_integer_)
  as.integer(names(chars)[[which.max(chars)]])
}

#' Warn once when the main text comes out below 7 pt (14 half-points)
#' @noRd
warn_small_text <- function(hp) {
  if (is.na(hp) || hp >= 14L) return(invisible(NULL))
  points <- hp / 2
  pt <- format(points)
  cli::cli_warn(
    c("Most of the diagram's text is {pt} pt, below the 7 pt that stays readable.",
      i = "Text shrinks with a diagram scaled to fit the page; use a wider page, landscape orientation, or split the diagram into smaller ones."),
    class = "mermaid2drawml_small_text", points = points
  )
}
