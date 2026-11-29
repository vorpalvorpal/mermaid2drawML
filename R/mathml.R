# R/mathml.R
# MathML (as KaTeX writes it, which is what Mermaid typesets `$$...$$` with)
# -> OMML, the markup of a Word equation. One small function per MathML
# element family; mml_node() picks one by the element's name. Nothing here
# touches the rest of the drawing: mathml_to_omml() takes a string and gives a
# string, so R/dml_text.R can put the equation among a paragraph's runs.
#
# The conversion follows what Microsoft Word itself writes, and the markup was
# checked in Word with twenty formulas. Every function below returns a
# character vector of OMML elements (the elements that replace the MathML
# one), and takes `ctx`, list(ctrl = the `<m:ctrlPr>` every structure ends
# its properties with, rpr = the Word run properties written into each run).

# The large operators Word draws as n-ary structures (sum, product, integral).
# ∑ ∏ ∐ ∫ ∬ ∭ ∮
.mml_nary_chars <- c("\u2211", "\u220f", "\u2210", "\u222b", "\u222c", "\u222d", "\u222e",
                     # ⋃ ⋂ ⋁ ⋀ ⨁ ⨂
                     "\u22c3", "\u22c2", "\u22c1", "\u22c0", "\u2a01", "\u2a02")

# Stretched braces and brackets over or under a base.
# ⏞ ⎴
.mml_brace_top <- c("\u23de", "\u23b4")
# ⏟ ⎵
.mml_brace_bot <- c("\u23df", "\u23b5")

# Bars over or under a base.
# ¯ ‾ ―
.mml_bar_chars <- c("\u00af", "\u203e", "\u2015")

# Accent characters and the combining mark Word writes for each (hat, tilde,
# dot, diaeresis, grave, acute, caron, breve, macron, arrow; spacing forms
# and their modifier-letter twins).
.mml_accents <- c("^" = "\u0302", "\u02c6" = "\u0302", "~" = "\u0303", "\u02dc" = "\u0303",
                  "\u02d9" = "\u0307", "\u00a8" = "\u0308", "`" = "\u0300",
                  "\u00b4" = "\u0301", "\u02c7" = "\u030c", "\u02d8" = "\u0306",
                  "\u02c9" = "\u0304", "\u2192" = "\u20d7", "\u20d7" = "\u20d7")

# Brackets that open and close a fence; the bars do both.
# ⟨ ⌈ ⌊ ⟦ 〈
.mml_fence_open <- c("(", "[", "{", "\u27e8", "\u2308", "\u230a", "\u27e6", "\u2329")
# ⟩ ⌉ ⌋ ⟧ 〉
.mml_fence_close <- c(")", "]", "}", "\u27e9", "\u2309", "\u230b", "\u27e7", "\u232a")
# ∣ ‖ ∥
.mml_fence_bar <- c("|", "\u2223", "\u2016", "\u2225")

# mathvariant -> m:sty, and -> m:scr
.mml_sty <- c(normal = "p", bold = "b", italic = "i", "bold-italic" = "bi")
.mml_scr <- c("double-struck" = "double-struck", script = "script", fraktur = "fraktur",
              "sans-serif" = "sans-serif", monospace = "monospace")

#' MathML as a Word equation
#'
#' @param mathml The `<math>` element as the browser serialised it.
#' @param rpr The Word run properties (`<w:rPr>...</w:rPr>`) written into the
#'   equation's runs and into each structure's `m:ctrlPr`, so that it has the
#'   label's size and colour.
#' @return One `<m:oMath>...</m:oMath>` string (prefix `m`, no namespace
#'   declarations: the document declares them), or `NULL` when `mathml` is
#'   not XML or its root is not `math`.
#' @noRd
mathml_to_omml <- function(mathml, rpr = "") {
  doc <- tryCatch(xml2::read_xml(mathml), error = function(e) NULL)
  if (is.null(doc) || !identical(xml2::xml_name(doc), "math")) return(NULL)
  ctx <- list(rpr = rpr, ctrl = if (nzchar(rpr)) xml_tag("m:ctrlPr", .children = rpr) else "<m:ctrlPr/>")
  xml_tag("m:oMath", .children = mml_row(xml2::xml_children(doc), ctx))
}

# ---- rows ------------------------------------------------------------------------

# A list of sibling nodes as OMML, in order. Siblings group here: a fence and
# the closing one make one m:d, a large operator takes the rest of the row as
# its operand.
mml_row <- function(nodes, ctx) {
  nodes <- as.list(nodes)
  if (length(nodes) == 0L) return(character())
  k <- nodes[[1]]
  rest <- nodes[-1]
  if (mml_is_fence_open(k)) {
    close_at <- mml_fence_end(rest)
    inner <- if (is.na(close_at)) rest else rest[seq_len(close_at - 1L)]
    after <- if (is.na(close_at)) list() else rest[-seq_len(close_at)]
    return(c(mml_fenced(k, if (!is.na(close_at)) rest[[close_at]], inner, ctx),
             mml_row(after, ctx)))
  }
  if (mml_is_nary(k)) return(mml_nary(k, rest, ctx))
  c(mml_node(k, ctx), mml_row(rest, ctx))
}

# One node as OMML, by the family its name belongs to.
mml_node <- function(node, ctx) {
  name <- xml2::xml_name(node)
  handler <- .mml_handlers[[name]]
  if (is.null(handler)) return(mml_unknown(node, ctx))
  handler(node, ctx)
}

# An argument of a structure: one node as a row of its own.
mml_arg <- function(tag, node, ctx) {
  xml_tag(tag, .children = if (!is.null(node)) mml_row(list(node), ctx))
}

# An element whose children are the content, a row.
mml_container <- function(node, ctx) mml_row(xml2::xml_children(node), ctx)

# Anything MathML or KaTeX has that this table does not: its children in a
# row, or its text when it has none; never dropped.
mml_unknown <- function(node, ctx) {
  kids <- xml2::xml_children(node)
  if (length(kids) > 0L) return(mml_row(kids, ctx))
  txt <- xml2::xml_text(node)
  if (nzchar(trimws(txt))) mml_run(txt, ctx) else character()
}

# `semantics` holds the presentation MathML first and annotations after it.
mml_semantics <- function(node, ctx) {
  kids <- xml2::xml_children(node)
  mml_row(if (length(kids) > 0L) kids[1L], ctx)
}

# ---- properties and runs -----------------------------------------------------------

# A structure's properties element: its own properties, then the control one.
mml_props <- function(tag, ctx, ...) xml_tag(tag, .children = c(c(...), ctx$ctrl))

mml_val <- function(tag, val) xml_tag(tag, "m:val" = val)

# One m:r: run properties of the equation's kind (m:rPr), the label's own
# (w:rPr), then the text.
mml_run <- function(text, ctx, props = character()) {
  xml_tag("m:r", .children = c(
    if (length(props) > 0L) xml_tag("m:rPr", .children = props),
    ctx$rpr,
    xml_tag("m:t", "xml:space" = "preserve", .children = xml_escape(text))
  ))
}

# The m:rPr children of a token with a `mathvariant`.
mml_variant_props <- function(variant) {
  if (is.na(variant)) return(character())
  c(if (variant %in% names(.mml_scr)) mml_val("m:scr", .mml_scr[[variant]]),
    if (variant %in% names(.mml_sty)) mml_val("m:sty", .mml_sty[[variant]])
    else if (variant %in% names(.mml_scr)) mml_val("m:sty", "p"))
}

# mi, mn, mo, ms. Function names (more than one letter) stand upright.
mml_token <- function(node, ctx) {
  text <- xml2::xml_text(node)
  # invisible times and invisible separator
  if (node_is_mo(node) && text %in% c("\u2062", "\u2063")) return(character())
  props <- mml_variant_props(xml2::xml_attr(node, "mathvariant"))
  if (xml2::xml_name(node) == "mi" && length(props) == 0L && nchar(text) > 1L) {
    props <- mml_val("m:sty", "p")
  }
  mml_run(text, ctx, props)
}

node_is_mo <- function(node) identical(xml2::xml_name(node), "mo")

# mtext is ordinary text: m:nor alone (the schema lets a run be normal text
# or carry a script and style, not both).
mml_text <- function(node, ctx) {
  mml_run(xml2::xml_text(node), ctx, "<m:nor/>")
}

# A space where the width is positive; negative and zero ones draw nothing.
mml_space <- function(node, ctx) {
  width <- suppressWarnings(as.numeric(sub("^\\s*(-?[0-9.]+).*$", "\\1", xml2::xml_attr(node, "width"))))
  if (length(width) == 1L && !is.na(width) && width > 0) mml_run(" ", ctx) else character()
}

# ---- fractions, roots, scripts -----------------------------------------------------------

mml_frac <- function(node, ctx) {
  kids <- xml2::xml_children(node)
  line <- suppressWarnings(as.numeric(sub("^\\s*(-?[0-9.]+).*$", "\\1", xml2::xml_attr(node, "linethickness"))))
  bare <- length(line) == 1L && !is.na(line) && line == 0
  xml_tag("m:f", .children = c(
    mml_props("m:fPr", ctx, if (bare) mml_val("m:type", "noBar")),
    mml_arg("m:num", mml_nth(kids, 1L), ctx), mml_arg("m:den", mml_nth(kids, 2L), ctx)))
}

mml_nth <- function(kids, i) if (length(kids) >= i) kids[[i]]

mml_sqrt <- function(node, ctx) {
  xml_tag("m:rad", .children = c(
    mml_props("m:radPr", ctx, mml_val("m:degHide", "1")), "<m:deg/>",
    xml_tag("m:e", .children = mml_container(node, ctx))))
}

mml_root <- function(node, ctx) {
  kids <- xml2::xml_children(node)
  xml_tag("m:rad", .children = c(
    mml_props("m:radPr", ctx), mml_arg("m:deg", mml_nth(kids, 2L), ctx),
    mml_arg("m:e", mml_nth(kids, 1L), ctx)))
}

mml_scripts <- function(node, ctx) {
  kids <- xml2::xml_children(node)
  name <- xml2::xml_name(node)
  tag <- c(msup = "m:sSup", msub = "m:sSub", msubsup = "m:sSubSup")[[name]]
  pr <- paste0(tag, "Pr")
  xml_tag(tag, .children = c(
    mml_props(pr, ctx), mml_arg("m:e", mml_nth(kids, 1L), ctx),
    if (name != "msup") mml_arg("m:sub", mml_nth(kids, 2L), ctx),
    if (name == "msup") mml_arg("m:sup", mml_nth(kids, 2L), ctx),
    if (name == "msubsup") mml_arg("m:sup", mml_nth(kids, 3L), ctx)))
}

# ---- large operators -----------------------------------------------------------------

mml_is_nary <- function(node) {
  name <- xml2::xml_name(node)
  base <- if (name %in% c("msub", "msup", "msubsup", "munder", "mover", "munderover")) {
    mml_nth(xml2::xml_children(node), 1L)
  } else if (name == "mo") node
  !is.null(base) && node_is_mo(base) && trimws(xml2::xml_text(base)) %in% .mml_nary_chars
}

# An operator (alone, or with limits written as scripts or as under/over) and
# the rest of its row as the operand.
mml_nary <- function(node, rest, ctx) {
  name <- xml2::xml_name(node)
  kids <- xml2::xml_children(node)
  base <- if (name == "mo") node else kids[[1]]
  at_side <- name %in% c("mo", "msub", "msup", "msubsup")
  has_sub <- name %in% c("msub", "msubsup", "munder", "munderover")
  has_sup <- name %in% c("msup", "msubsup", "mover", "munderover")
  sub <- if (has_sub) mml_nth(kids, 2L)
  sup <- if (has_sup) mml_nth(kids, if (has_sub) 3L else 2L)
  xml_tag("m:nary", .children = c(
    mml_props("m:naryPr", ctx,
              mml_val("m:chr", trimws(xml2::xml_text(base))),
              mml_val("m:limLoc", if (at_side) "subSup" else "undOvr"),
              if (is.null(sub)) mml_val("m:subHide", "1"),
              if (is.null(sup)) mml_val("m:supHide", "1")),
    mml_arg("m:sub", sub, ctx), mml_arg("m:sup", sup, ctx),
    xml_tag("m:e", .children = mml_row(rest, ctx))))
}

# ---- over, under, accents ------------------------------------------------------------------

# munder, mover, munderover: a brace, a bar or an accent over or under the
# base, else a limit.
mml_limit <- function(node, ctx) {
  name <- xml2::xml_name(node)
  kids <- xml2::xml_children(node)
  if (name == "munderover") return(mml_under_over(kids, ctx))
  top <- name == "mover"
  base <- mml_nth(kids, 1L)
  mark <- mml_nth(kids, 2L)
  char <- if (!is.null(mark) && node_is_mo(mark)) trimws(xml2::xml_text(mark)) else NA_character_
  if (!is.na(char) && char %in% (if (top) .mml_brace_top else .mml_brace_bot)) {
    return(xml_tag("m:groupChr", .children = c(
      mml_props("m:groupChrPr", ctx, mml_val("m:chr", char), mml_val("m:pos", if (top) "top" else "bot"),
                mml_val("m:vertJc", if (top) "bot" else "top")),
      mml_arg("m:e", base, ctx))))
  }
  if (!is.na(char) && char %in% .mml_bar_chars) {
    return(xml_tag("m:bar", .children = c(
      mml_props("m:barPr", ctx, mml_val("m:pos", if (top) "top" else "bot")),
      mml_arg("m:e", base, ctx))))
  }
  accent <- top && !is.na(char) && (char %in% names(.mml_accents) || identical(xml2::xml_attr(node, "accent"), "true"))
  if (accent) {
    return(xml_tag("m:acc", .children = c(
      mml_props("m:accPr", ctx, mml_val("m:chr", mml_accent_char(char))),
      mml_arg("m:e", base, ctx))))
  }
  tag <- if (top) "m:limUpp" else "m:limLow"
  xml_tag(tag, .children = c(mml_props(paste0(tag, "Pr"), ctx), mml_arg("m:e", base, ctx),
                             mml_arg("m:lim", mark, ctx)))
}

mml_accent_char <- function(char) {
  if (char %in% names(.mml_accents)) .mml_accents[[char]] else char
}

# The limit below the base, in a limit above it.
mml_under_over <- function(kids, ctx) {
  inner <- xml_tag("m:limLow", .children = c(
    mml_props("m:limLowPr", ctx), mml_arg("m:e", mml_nth(kids, 1L), ctx),
    mml_arg("m:lim", mml_nth(kids, 2L), ctx)))
  xml_tag("m:limUpp", .children = c(
    mml_props("m:limUppPr", ctx), xml_tag("m:e", .children = inner),
    mml_arg("m:lim", mml_nth(kids, 3L), ctx)))
}

# ---- fences ----------------------------------------------------------------------------------

mml_is_fence <- function(node) {
  node_is_mo(node) && (identical(xml2::xml_attr(node, "fence"), "true") ||
                         identical(xml2::xml_attr(node, "stretchy"), "true"))
}

mml_char <- function(node) trimws(xml2::xml_text(node))

# An opening fence: a bracket, or a bar with a closing one to follow.
mml_is_fence_open <- function(node) {
  mml_is_fence(node) && mml_char(node) %in% c(.mml_fence_open, .mml_fence_bar)
}

mml_is_fence_close <- function(node) {
  mml_is_fence(node) && mml_char(node) %in% c(.mml_fence_close, .mml_fence_bar)
}

# The index in `nodes` of the fence that closes the one before them, NA when
# the row ends first (the missing side of `cases`).
mml_fence_end <- function(nodes) {
  depth <- 0L
  for (i in seq_along(nodes)) {
    n <- nodes[[i]]
    if (mml_is_fence_close(n) && depth == 0L) return(i)
    if (mml_is_fence_close(n)) depth <- depth - 1L
    else if (mml_is_fence_open(n)) depth <- depth + 1L
  }
  NA_integer_
}

mml_fenced <- function(open, close, inner, ctx) {
  xml_tag("m:d", .children = c(
    mml_props("m:dPr", ctx, mml_val("m:begChr", mml_char(open)),
              mml_val("m:endChr", if (!is.null(close)) mml_char(close) else "")),
    xml_tag("m:e", .children = mml_row(inner, ctx))))
}

# ---- tables -----------------------------------------------------------------------------------

mml_table <- function(node, ctx) {
  rows <- purrr::map(xml2::xml_children(node), function(tr) {
    cells <- xml2::xml_children(tr)
    if (xml2::xml_name(tr) == "mlabeledtr") cells[-1] else cells
  })
  width <- max(lengths(rows), 1L)
  align <- mml_column_aligns(xml2::xml_attr(node, "columnalign"), width)
  mats <- purrr::map_chr(rows, function(cells) {
    held <- purrr::map_chr(cells, function(td) xml_tag("m:e", .children = mml_container(td, ctx)))
    xml_tag("m:mr", .children = c(held, rep("<m:e/>", width - length(cells))))
  })
  xml_tag("m:m", .children = c(
    mml_props("m:mPr", ctx, mml_val("m:baseJc", "center"), mml_val("m:plcHide", "1"),
              xml_tag("m:mcs", .children = mml_columns(align))),
    mats))
}

# `columnalign` ("left center") as one of left, center, right per column.
mml_column_aligns <- function(spec, width) {
  words <- if (is.na(spec)) "center" else strsplit(trimws(spec), "\\s+")[[1]]
  words <- if (length(words) == 0L) "center" else words
  ifelse(rep_len(words, width) %in% c("left", "right"), rep_len(words, width), "center")
}

# Neighbouring columns of one alignment make one m:mc.
mml_columns <- function(align) {
  runs <- rle(align)
  purrr::map2_chr(runs$lengths, runs$values, function(n, al) {
    xml_tag("m:mc", .children = xml_tag("m:mcPr", .children = c(
      mml_val("m:count", n), mml_val("m:mcJc", al))))
  })
}

# \phantom: takes room, shows nothing.
mml_phantom <- function(node, ctx) {
  xml_tag("m:phant", .children = c(
    mml_props("m:phantPr", ctx, mml_val("m:show", "0")),
    xml_tag("m:e", .children = mml_container(node, ctx))))
}

# ---- dispatch -----------------------------------------------------------------------------------

.mml_handlers <- c(
  rlang::set_names(rep(list(mml_container), 6L),
                   c("math", "mrow", "mstyle", "mpadded", "merror", "menclose")),
  list(semantics = mml_semantics, annotation = function(node, ctx) character(),
       "annotation-xml" = function(node, ctx) character()),
  rlang::set_names(rep(list(mml_token), 4L), c("mi", "mn", "mo", "ms")),
  list(mtext = mml_text, mspace = mml_space, mfrac = mml_frac, msqrt = mml_sqrt,
       mroot = mml_root, mphantom = mml_phantom, mtable = mml_table),
  rlang::set_names(rep(list(mml_scripts), 3L), c("msup", "msub", "msubsup")),
  rlang::set_names(rep(list(mml_limit), 3L), c("munder", "mover", "munderover"))
)

# ---- the drawing's formulas ------------------------------------------------------------------

#' Set aside the formulas Word cannot be given
#'
#' A formula whose MathML does not convert is written as the ordinary text of
#' its run: its `math` is set to NA here, so every later step (fit, spacing,
#' size of the box) treats it as text.
#' @param items The scene's items.
#' @return list(items, broken = whether any formula was set aside, any =
#'   whether any formula is left).
#' @noRd
settle_math <- function(items) {
  settle_text <- function(text) {
    if (is.null(text)) return(list(text = NULL, broken = FALSE, any = FALSE))
    rows <- purrr::map(text$rows, function(r) {
      maths <- r[["math"]]
      if (is.null(maths)) return(list(row = r, broken = FALSE, any = FALSE))
      bad <- !is.na(maths) & purrr::map_lgl(maths, function(m) is.na(m) || is.null(mathml_to_omml(m)))
      r$math[bad] <- NA_character_
      list(row = r, broken = any(bad), any = any(!is.na(r$math)))
    })
    text$rows <- purrr::map(rows, "row")
    list(text = text, broken = any(purrr::map_lgl(rows, "broken")),
         any = any(purrr::map_lgl(rows, "any")))
  }
  if (is.null(items$text)) return(list(items = items, broken = FALSE, any = FALSE))
  done <- purrr::map(items$text, settle_text)
  items$text <- purrr::map(done, "text")
  list(items = items, broken = any(purrr::map_lgl(done, "broken")),
       any = any(purrr::map_lgl(done, "any")))
}
