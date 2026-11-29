# The public wrappers, offline: render_mermaid() is mocked to return
# a bridge fixture. Page layout, orientation and sections are in test-page.R.

code <- "flowchart TD\n  A --> B"

# Mock render_mermaid() with a fixture and record the arguments it was given.
local_capturing_render <- function(fixture = "default-theme", env = parent.frame()) {
  seen <- rlang::env(calls = list())
  render <- fixture_render(fixture)
  testthat::local_mocked_bindings(
    render_mermaid = function(mermaid_code, timeout = 120L, config = NULL, ...) {
      seen$calls <- c(seen$calls, list(list(mermaid_code = mermaid_code, timeout = timeout,
                                            config = config)))
      render
    },
    .env = env
  )
  seen
}

body_doc <- function(rdocx) officer::docx_body_xml(rdocx)

# -- Signatures ----------------------------------------------------------------

test_that("the wrappers keep their signatures, the sizing arguments just before ...", {
  # Positional callers rely on everything up to mermaid_config staying put.
  expect_equal(names(formals(mermaid_to_word)),
               c("mermaid_code", "start_id", "timeout", "orientation", "auto_aspect",
                 "page_margins_in", "mermaid_config", "max_scale", "page_width_in",
                 "page_height_in", "..."))
  expect_equal(names(formals(body_add_mermaid)),
               c("doc", "mermaid_code", "start_id", "timeout", "orientation", "auto_aspect",
                 "page_margins_in", "mermaid_config", "max_scale", "page_width_in",
                 "page_height_in", "..."))
  fns <- list(mermaid_to_word = mermaid_to_word, body_add_mermaid = body_add_mermaid)
  for (fn in names(fns)) {
    f <- formals(fns[[fn]])
    expect_null(f$mermaid_config, info = fn)
    expect_equal(f$max_scale, 1, info = fn)
    expect_null(f$page_width_in, info = fn)
    expect_null(f$page_height_in, info = fn)
  }
})

# -- mermaid_to_word() ---------------------------------------------------------

test_that("mermaid_to_word() returns a mermaid_word_diagram with the documented fields", {
  local_mock_render("default-theme")
  d <- mermaid_to_word(code)
  expect_s3_class(d, "mermaid_word_diagram")
  expect_true(all(c("xml", "scene", "type", "next_id", "orientation", "margins") %in% names(d)))
  expect_false("svg_data" %in% names(d))
  expect_type(d$xml, "character")
  expect_no_error(dml_doc(d$xml))
  expect_s3_class(d$scene, "mermaid_scene")
  expect_equal(d$type, "flowchart-v2")
  expect_true(rlang::is_integerish(d$next_id))
  expect_equal(d$orientation, "portrait")
  expect_null(d$margins)
})

test_that("mermaid_to_word() passes start_id and returns the next free id", {
  local_mock_render("default-theme")
  d <- mermaid_to_word(code, start_id = 10L)
  ids <- all_ids(dml_doc(d$xml))
  expect_equal(ids[1], 10L)
  expect_equal(d$next_id, 10L + length(ids))
})

test_that("mermaid_to_word(code, start_id =, word_font_family =) works as other code calls it", {
  local_mock_render("default-theme")
  d <- mermaid_to_word(code, start_id = 3L, word_font_family = "Myriad Pro")
  doc <- dml_doc(d$xml)
  fonts <- xfind(doc, "//w:rPr/w:rFonts")
  expect_gt(length(fonts), 0L)
  expect_true(all(xattr(fonts, "w:ascii") == "Myriad Pro"))
  expect_equal(xattr(doc_pr(doc), "id"), "3")
})

test_that("the sizing arguments give the XML build_diagram_xml() gives for them", {
  # The call other code makes: the named sizing arguments reach the drawing
  # exactly as they did when they went through `...`.
  local_mock_render("default-theme")
  d <- mermaid_to_word(code, start_id = 5, orientation = "portrait", page_width_in = 6,
                       page_height_in = 8, word_font_family = "Segoe UI")
  direct <- build_diagram_xml(fixture_render("default-theme"), start_id = 5L,
                              page_width_in = 6, page_height_in = 8,
                              word_font_family = "Segoe UI")
  expect_identical(d$xml, direct$xml)
  expect_equal(d$next_id, direct$next_id)
  expect_equal(d$orientation, "portrait")
})

test_that("max_scale reaches the drawing", {
  local_mock_render("default-theme")
  half <- mermaid_to_word(code, orientation = "portrait", max_scale = 0.5)
  direct <- build_diagram_xml(fixture_render("default-theme"), max_scale = 0.5,
                              page_width_in = 6.27, page_height_in = 9.69)
  expect_identical(half$xml, direct$xml)
})

test_that("mermaid_config is passed to render_mermaid(config = )", {
  seen <- local_capturing_render()
  mermaid_to_word(code, mermaid_config = list(theme = "forest"))
  expect_length(seen$calls, 1L)
  expect_equal(seen$calls[[1]]$config, list(theme = "forest"))
  expect_equal(seen$calls[[1]]$mermaid_code, code)

  mermaid_to_word(code)
  expect_null(seen$calls[[2]]$config)
})

test_that("timeout is passed to render_mermaid()", {
  seen <- local_capturing_render()
  mermaid_to_word(code, timeout = 7L)
  expect_equal(seen$calls[[1]]$timeout, 7L)
})

test_that("arguments in ... reach build_diagram_xml()", {
  local_mock_render("default-theme")
  natural <- mermaid_to_word(code)
  filled <- mermaid_to_word(code, max_scale = Inf)
  expect_gt(root_ext(dml_doc(filled$xml))[["cx"]], root_ext(dml_doc(natural$xml))[["cx"]])

  left <- mermaid_to_word(code, align = "left")
  expect_equal(xattr(xfirst(dml_doc(left$xml), "/w:p/w:pPr/w:jc"), "w:val"), "left")

  big <- mermaid_to_word(code, font_scale = 1.5)
  expect_true(all(xnum(xfind(dml_doc(big$xml), "//w:rPr/w:sz"), "w:val") == 36))
})

test_that("an unknown argument in ... is an error; a removed one only warns", {
  local_mock_render("default-theme")
  expect_error(mermaid_to_word(code, no_such_option = 1), "no_such_option")
  expect_warning(mermaid_to_word(code, default_fill = "FFFFFF"),
                 class = "mermaid2drawml_deprecated")
})

test_that("custom margins do not trigger a deprecation warning", {
  local_mock_render("default-theme")
  expect_no_warning(mermaid_to_word(code, page_margins_in = 0.5),
                    class = "mermaid2drawml_deprecated")
})

test_that("the scene in the result is the one the XML was built from", {
  local_mock_render("flowchart-paint")
  d <- mermaid_to_word(code)
  expect_identical(build_diagram_xml(d$scene)$xml, d$xml)
})

# -- format() and print() ------------------------------------------------------

test_that("format() names the type, shape count, id range and orientation", {
  local_mock_render("default-theme")
  d <- mermaid_to_word(code, start_id = 5L)
  txt <- paste(format(d), collapse = "\n")
  expect_type(format(d), "character")
  n_shapes <- sum(d$scene$items$kind != "group")
  expect_match(txt, "flowchart-v2", fixed = TRUE)
  expect_match(txt, paste0("\\b", n_shapes, "\\b"))
  expect_match(txt, paste0("\\b5\\s*(-|\u2013|to)+\\s*", d$next_id - 1L, "\\b"))
  expect_false(grepl("\\b1\\s*(-|\u2013)", txt))
  expect_match(txt, "portrait", fixed = TRUE)
})

test_that("format() shows the margins only when they were set", {
  local_mock_render("default-theme")
  plain <- paste(format(mermaid_to_word(code)), collapse = "\n")
  with_margins <- paste(format(mermaid_to_word(code, page_margins_in = 0.5)), collapse = "\n")
  expect_false(grepl("margin", plain, ignore.case = TRUE))
  expect_match(with_margins, "margin", ignore.case = TRUE)
  expect_match(with_margins, "0.5", fixed = TRUE)
})

test_that("print() shows the summary and returns the diagram invisibly", {
  local_mock_render("default-theme")
  d <- mermaid_to_word(code, start_id = 5L)
  expect_snapshot(print(d))
  vis <- NULL
  suppressMessages(utils::capture.output(vis <- withVisible(print(d))))
  expect_false(vis$visible)
  expect_identical(vis$value, d)
})

test_that("print() with custom margins", {
  local_mock_render("default-theme")
  expect_snapshot(print(mermaid_to_word(code, page_margins_in = c(top = 0.5, left = 0.75))))
})

# -- body_add_mermaid() --------------------------------------------------------

test_that("body_add_mermaid() returns an rdocx whose body holds the drawing", {
  local_mock_render("default-theme")
  doc <- body_add_mermaid(officer::read_docx(), code)
  expect_s3_class(doc, "rdocx")
  body <- body_doc(doc)
  expect_length(xfind(body, "//wp:inline/wp:docPr[@name='mermaid:diagram']"), 1L)
  expect_length(xfind(body, "//wp:inline//wpg:wgp"), 1L)
  expect_gt(length(xfind(body, "//wps:wsp")), 3L)
  expect_gt(length(xfind(body, "//wps:cNvPr[starts-with(@name, 'mermaid:node:')]")), 0L)
})

test_that("two body_add_mermaid() calls on one document share no ids", {
  local_mock_render("default-theme")
  doc <- officer::read_docx()
  doc <- body_add_mermaid(doc, code)
  doc <- body_add_mermaid(doc, code)
  ids <- all_ids(body_doc(doc))
  expect_gt(length(ids), 10L)
  expect_false(anyDuplicated(ids) > 0L)
  expect_length(xfind(body_doc(doc), "//wp:inline"), 2L)
})

test_that("body_add_mermaid() passes mermaid_config and ... through", {
  seen <- local_capturing_render()
  doc <- body_add_mermaid(officer::read_docx(), code, mermaid_config = list(theme = "dark"),
                          max_scale = Inf)
  expect_equal(seen$calls[[1]]$config, list(theme = "dark"))
  cx <- xnum(xfirst(body_doc(doc), "//wpg:wgp/wpg:grpSpPr/a:xfrm/a:ext"), "cx")
  natural <- root_ext(dml_doc(mermaid_to_word(code)$xml))[["cx"]]
  expect_gt(cx, natural)
})

test_that("a saved document with a diagram opens as a docx", {
  local_mock_render("flowchart-paint")
  path <- withr::local_tempfile(fileext = ".docx")
  doc <- body_add_mermaid(officer::read_docx(), code)
  expect_no_error(print(doc, target = path))
  expect_gt(file.size(path), 5000)
  expect_s3_class(officer::read_docx(path), "rdocx")
})

# -- mermaid_to_word() on a list of diagrams ------------------------------------

test_that("mermaid_to_word() on a list threads the ids from one diagram to the next", {
  st <- local_mock_bridge(bridge_ok(bridge_array(fixture_json("pie"),
                                                 fixture_json("default-theme"))))
  ds <- quietly_expected(mermaid_to_word(list(code_pie, code_flow), start_id = 10))
  expect_equal(st$runs, 1L)
  expect_type(ds, "list")
  expect_length(ds, 2L)
  expect_s3_class(ds[[1]], "mermaid_word_diagram")
  expect_s3_class(ds[[2]], "mermaid_word_diagram")
  expect_equal(ds[[1]]$type, fixture_render("pie")$type)
  expect_equal(ds[[2]]$type, fixture_render("default-theme")$type)

  expect_equal(ds[[1]]$start_id, 10L)
  expect_equal(ds[[2]]$start_id, ds[[1]]$next_id)
  ids1 <- all_ids(dml_doc(ds[[1]]$xml))
  ids2 <- all_ids(dml_doc(ds[[2]]$xml))
  expect_equal(ids1[[1]], 10L)
  expect_equal(ids2[[1]], ds[[1]]$next_id)
  expect_equal(ds[[2]]$next_id, ds[[1]]$next_id + length(ids2))
  expect_false(anyDuplicated(c(ids1, ids2)) > 0L)
})

test_that("mermaid_to_word() on a list of one gives a list of one diagram", {
  local_mock_bridge()
  ds <- quietly_expected(mermaid_to_word(list(code_pie), start_id = 3))
  expect_type(ds, "list")
  expect_length(ds, 1L)
  expect_s3_class(ds[[1]], "mermaid_word_diagram")
  expect_equal(ds[[1]]$start_id, 3L)
})

# -- body_add_mermaid() on a list of diagrams (W8) ----------------------------------

# The first and the last docPr ids of each inline drawing in a body.
inline_id_ranges <- function(body) {
  purrr::map(as.list(xfind(body, "//wp:inline")), function(n) {
    ids <- as.integer(xattr(xfind(n, ".//wp:docPr | .//wps:cNvPr | .//wpg:cNvPr"), "id"))
    c(first = ids[[1]], n = length(ids))
  })
}

test_that("body_add_mermaid() on a list adds the diagrams in order, in one bridge launch", {
  st <- local_mock_bridge(bridge_ok(bridge_array(fixture_json("pie"),
                                                 fixture_json("default-theme"))))
  doc <- quietly_expected(body_add_mermaid(officer::read_docx(), list(code_pie, code_flow)))
  expect_equal(st$runs, 1L)
  expect_s3_class(doc, "rdocx")
  body <- body_doc(doc)
  expect_length(xfind(body, "//wp:inline/wp:docPr[@name='mermaid:diagram']"), 2L)
  ids <- all_ids(body)
  expect_false(anyDuplicated(ids) > 0L)
  # shape ids continue from one diagram to the next
  r <- inline_id_ranges(body)
  expect_equal(r[[2]][["first"]], r[[1]][["first"]] + r[[1]][["n"]])
})

test_that("body_add_mermaid() on a list calls render_mermaid() once, with the list", {
  seen <- rlang::env(calls = 0L, code = NULL)
  renders <- list(fixture_render("pie"), fixture_render("default-theme"))
  testthat::local_mocked_bindings(
    render_mermaid = function(mermaid_code, ...) {
      seen$calls <- seen$calls + 1L
      seen$code <- mermaid_code
      renders
    }
  )
  quietly_expected(body_add_mermaid(officer::read_docx(), list(code_pie, code_flow)))
  expect_equal(seen$calls, 1L)
  expect_equal(seen$code, list(code_pie, code_flow))
})

# The body of a document made by adding each fixture with its own call.
sequential_body <- function(fixtures, codes, ...) {
  doc <- officer::read_docx()
  for (i in seq_along(fixtures)) {
    local_mock_render(fixtures[[i]])
    doc <- quietly_expected(body_add_mermaid(doc, codes[[i]], ...))
  }
  as.character(body_doc(doc))
}

test_that("each diagram of a list is added exactly as a single call would add it", {
  local_mock_bridge(bridge_ok(bridge_array(fixture_json("pie"), fixture_json("default-theme"))))
  listed <- quietly_expected(body_add_mermaid(officer::read_docx(), list(code_pie, code_flow)))
  one_by_one <- sequential_body(c("pie", "default-theme"), list(code_pie, code_flow))
  expect_identical(as.character(body_doc(listed)), one_by_one)
})

test_that("a list of landscape diagrams gives each its own section, as single calls do", {
  local_mock_bridge(bridge_ok(bridge_array(fixture_json("pie"), fixture_json("default-theme"))))
  listed <- quietly_expected(body_add_mermaid(officer::read_docx(), list(code_pie, code_flow),
                                              orientation = "landscape"))
  one_by_one <- sequential_body(c("pie", "default-theme"), list(code_pie, code_flow),
                                orientation = "landscape")
  expect_identical(as.character(body_doc(listed)), one_by_one)
  expect_gte(length(xfind(body_doc(listed), "//w:sectPr")), 2L)
})

test_that("a diagram of a list that failed stops the call, naming its position, adding nothing", {
  bad <- list(kind = "syntax", message = "Parse error on line 2: unexpected boom")
  local_mock_bridge(bridge_ok(bridge_array(fixture_json("pie"), failure_json(bad),
                                           fixture_json("pie"))))
  doc <- officer::read_docx()
  before <- as.character(body_doc(doc))
  expect_error(body_add_mermaid(doc, list(code_pie, "flowchart TD\n A -->", code_pie)),
               "diagram 2 of 3")
  expect_error(body_add_mermaid(doc, list(code_pie, "flowchart TD\n A -->", code_pie)),
               "unexpected boom")
  expect_length(xfind(body_doc(doc), "//wp:inline"), 0L)
  expect_identical(as.character(body_doc(doc)), before)
})

test_that("a failed diagram of a list keeps its class and its fields", {
  syntax <- list(kind = "syntax", message = "Parse error on line 2: unexpected boom")
  local_mock_bridge(bridge_ok(bridge_array(fixture_json("pie"), failure_json(syntax),
                                           fixture_json("pie"))))
  codes <- list(code_pie, "flowchart TD\n A -->", code_pie)
  err <- tryCatch(body_add_mermaid(officer::read_docx(), codes),
                  mermaid2drawml_syntax_error = identity)
  expect_s3_class(err, "mermaid2drawml_syntax_error")
  expect_match(err$mermaid_message, "unexpected boom")
  expect_match(conditionMessage(err), "diagram 2 of 3")

  slow <- list(kind = "timeout", message = "Page did not finish")
  local_mock_bridge(bridge_ok(bridge_array(fixture_json("pie"), failure_json(slow),
                                           fixture_json("pie"))))
  err <- tryCatch(body_add_mermaid(officer::read_docx(), codes, timeout = 60L),
                  mermaid2drawml_timeout = identity)
  expect_s3_class(err, "mermaid2drawml_timeout")
  expect_equal(err$timeout, 60L)
  expect_match(err$mermaid_message, "did not finish")
  expect_match(conditionMessage(err), "diagram 2 of 3")
})

test_that("body_add_mermaid() on an empty list is a bad-input error", {
  local_mock_bridge()
  expect_error(body_add_mermaid(officer::read_docx(), list()),
               class = "mermaid2drawml_bad_input")
})

test_that("body_add_mermaid() on a single string still adds one diagram", {
  st <- local_mock_bridge()
  doc <- quietly_expected(body_add_mermaid(officer::read_docx(), code_pie))
  expect_equal(st$runs, 1L)
  expect_length(xfind(body_doc(doc), "//wp:inline"), 1L)
})
