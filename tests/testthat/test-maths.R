# Maths as Word equations (rules M2 to M4) and the pinned package list (N1).
# MathML as KaTeX writes it (the browser's own, from the 20 formulas proven in
# Word) goes in; OMML comes out. Assertions are on structure, not on whole
# strings: which elements, their order, key attributes, texts and counts.
#
# Interface readings (the spec leaves them open):
#   - mathml_to_omml(mathml, rpr = "") is called as an internal function of
#     the package (testthat's load_all environment) and returns a length-one
#     character vector, or NULL.
#   - Adjacent tokens may be merged into one m:r (the proven OMML does it), so
#     tests read the TEXT of all m:t joined, never the number of m:r.
#   - "True" for OMML on/off values (degHide, subHide, supHide) is "1"; a test
#     that has to cope with a reading accepts "1", "on" and "true". degHide
#     for msqrt is checked as exactly "1", as the spec writes it.
#   - A groupChr's position is read from `m:pos/@m:val` (the spec's wording);
#     `m:chr/@m:pos` (the form of the proven markup) is accepted too.
#   - A bridge run's maths is the run field `math` (chr) beside `t`; a scene's
#     run table has the column `math`, NA for an ordinary run, and no such
#     column when the diagram holds no maths.
#   - A text prim's `align` follows its anchor: start left, middle center, end
#     right (as the rest of the package reads an HTML text's anchor).
#   - The fit slack, the 1.3 height and X3's width for a free text box are
#     checked with `word_font_family = "Segoe UI"` where the width is read, so
#     that "the slack in force" is 1.15 under either reading of the spec.
#   - The unsupported warning names maths in its `tags` ("math") or in its
#     message; either is accepted.
#   - The `xmlns:m` declaration is checked as present when the diagram holds
#     maths (not as absent otherwise: the spec says "if simple").

# -- Helpers -----------------------------------------------------------------------

math_ns <- c(dml_ns, m = "http://schemas.openxmlformats.org/officeDocument/2006/math")
ofind <- function(x, xpath) xml2::xml_find_all(x, xpath, ns = math_ns)
ofirst <- function(x, xpath) xml2::xml_find_first(x, xpath, ns = math_ns)
oattr <- function(x, attr) xml2::xml_attr(x, attr, ns = math_ns)
oname <- function(x) xml2::xml_name(xml2::xml_children(x), ns = math_ns)   # "m:sSup", "w:rPr"
lname <- function(x) xml2::xml_name(xml2::xml_children(x))                # local names

# MathML as the browser holds it.
mm <- function(body, display = "block") {
  sprintf('<math xmlns="http://www.w3.org/1998/Math/MathML" display="%s">%s</math>',
          display, body)
}

# mathml_to_omml() parsed (inside a root declaring m and w), or a test failure.
omml <- function(body, rpr = "", raw = FALSE) {
  mml <- if (raw) body else mm(body)
  out <- mathml_to_omml(mml, rpr = rpr)
  expect_type(out, "character")
  expect_length(out, 1L)
  expect_match(out, "^<m:oMath[ >]")
  expect_match(out, "</m:oMath>$")
  expect_false(grepl("xmlns", out, fixed = TRUE))
  xml2::read_xml(sprintf('<root xmlns:m="%s" xmlns:w="%s">%s</root>',
                         math_ns[["m"]], math_ns[["w"]], out))
}

# The equation's own text: every m:t, joined.
otext <- function(x) paste(xml2::xml_text(ofind(x, ".//m:t")), collapse = "")
# The text of the nodes an XPath finds, joined.
ptext <- function(x, xpath) paste(xml2::xml_text(ofind(x, xpath)), collapse = "")

truthy <- function(v) v %in% c("1", "on", "true")

RPR <- paste0('<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>',
              '<w:color w:val="FF0000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>')

# Formula bodies (the browser's MathML, from the proven set, or hand-written
# where the set has no case).
f_sup   <- '<msup><mi>x</mi><mn>2</mn></msup>'
f_sub   <- '<msub><mi>c</mi><mn>1</mn></msub>'
f_subsup <- '<msubsup><mi>x</mi><mi>i</mi><mn>2</mn></msubsup>'
f_frac  <- '<mfrac><mn>1</mn><mn>2</mn></mfrac>'
f_nobar <- '<mfrac linethickness="0"><mi>n</mi><mi>k</mi></mfrac>'
f_sqrt  <- '<msqrt><mrow><mi>x</mi><mo>+</mo><mn>3</mn></mrow></msqrt>'
f_root  <- '<mroot><mi>y</mi><mn>3</mn></mroot>'
f_sum   <- paste0('<munderover><mo>∑</mo><mrow><mi>i</mi><mo>=</mo><mn>1</mn></mrow>',
                  '<mi>n</mi></munderover><msup><mi>i</mi><mn>2</mn></msup>')
f_int   <- '<msubsup><mo>∫</mo><mn>0</mn><mi mathvariant="normal">∞</mi></msubsup>'
f_lim   <- paste0('<munder><mrow><mi>lim</mi><mo>⁡</mo></mrow>',
                  '<mrow><mi>x</mi><mo>→</mo><mn>0</mn></mrow></munder>')
f_limup <- '<mover><mi>x</mi><mi>y</mi></mover>'
f_brace_over <- paste0('<mover><mover><mrow><mi>a</mi><mo>+</mo><mi>b</mi></mrow>',
                       '<mo stretchy="true">⏞</mo></mover><mtext>note</mtext></mover>')
f_brace_under <- paste0('<munder><munder><mrow><mi>a</mi><mo>+</mo><mi>b</mi></mrow>',
                        '<mo stretchy="true">⏟</mo></munder><mtext>sum</mtext></munder>')
f_acc   <- '<mover accent="true"><mi>x</mi><mo>^</mo></mover>'
f_bar   <- '<mover><mi>x</mi><mo>‾</mo></mover>'
f_fence <- paste0('<msup><mrow><mo fence="true">(</mo><mfrac><mi>a</mi><mi>b</mi></mfrac>',
                  '<mo fence="true">)</mo></mrow><mi>n</mi></msup>')
f_matrix <- paste0('<mrow><mo fence="true">(</mo><mtable rowspacing="0.16em">',
                   '<mtr><mtd><mstyle scriptlevel="0" displaystyle="false"><mi>a</mi></mstyle></mtd>',
                   '<mtd><mstyle scriptlevel="0" displaystyle="false"><mi>b</mi></mstyle></mtd></mtr>',
                   '<mtr><mtd><mstyle scriptlevel="0" displaystyle="false"><mi>c</mi></mstyle></mtd>',
                   '<mtd><mstyle scriptlevel="0" displaystyle="false"><mi>d</mi></mstyle></mtd></mtr>',
                   '</mtable><mo fence="true">)</mo></mrow>')
f_cases <- paste0('<mi>x</mi><mo>=</mo><mrow><mo fence="true">{</mo><mtable rowspacing="0.36em">',
                  '<mtr><mtd><mstyle scriptlevel="0" displaystyle="false"><mi>a</mi></mstyle></mtd>',
                  '<mtd><mstyle scriptlevel="0" displaystyle="false"><mrow><mtext>if </mtext><mi>b</mi></mrow></mstyle></mtd></mtr>',
                  '<mtr><mtd><mstyle scriptlevel="0" displaystyle="false"><mi>c</mi></mstyle></mtd>',
                  '<mtd><mstyle scriptlevel="0" displaystyle="false"><mrow><mtext>if </mtext><mi>d</mi></mrow></mstyle></mtd></mtr>',
                  '</mtable></mrow>')

# -- M3. mathml_to_omml(): the result and the properties --------------------------------

test_that("M3: the result is one m:oMath string with no namespace declarations", {
  doc <- omml(f_sup)
  expect_equal(xml2::xml_name(xml2::xml_children(doc)), "oMath")
  expect_length(ofind(doc, "/root/m:oMath"), 1L)
})

test_that("M3: MathML without a namespace declaration converts too", {
  doc <- omml('<math><mi>x</mi><mo>+</mo><mn>1</mn></math>', raw = TRUE)
  expect_equal(otext(doc), "x+1")
})

test_that("M3: input that does not parse as XML gives NULL", {
  expect_null(mathml_to_omml("<math><mi>x</mi>"))
  expect_null(mathml_to_omml("this is not XML"))
  expect_null(mathml_to_omml(""))
})

test_that("M3: a root that is not `math` gives NULL", {
  expect_null(mathml_to_omml("<mrow><mi>x</mi></mrow>"))
  expect_null(mathml_to_omml("<svg xmlns=\"http://www.w3.org/2000/svg\"/>"))
})

test_that("M3: every m:t keeps its spaces (xml:space=preserve) and text is escaped", {
  out <- mathml_to_omml(mm('<mo>&lt;</mo><mi>a</mi><mo>&amp;</mo><mtext>if x</mtext>'))
  n_t <- lengths(regmatches(out, gregexpr("<m:t[ >]", out)))
  n_pres <- lengths(regmatches(out, gregexpr('<m:t xml:space="preserve">', out, fixed = TRUE)))
  expect_gt(n_t, 0L)
  expect_equal(n_pres, n_t)
  doc <- xml2::read_xml(sprintf('<root xmlns:m="%s">%s</root>', math_ns[["m"]], out))
  expect_equal(otext(doc), "<a&if x")
})

# -- M3. The mapping table -------------------------------------------------------------

test_that("M3: math, mrow, mstyle, mpadded and semantics become their children in order", {
  doc <- omml('<mrow><mstyle displaystyle="true"><mpadded width="0"><mi>q</mi></mpadded><mn>7</mn></mstyle></mrow>')
  expect_equal(otext(doc), "q7")
  expect_false(grepl("<mrow|<mstyle|<mpadded|<math", as.character(doc)))
  doc <- omml(paste0('<semantics><mrow><mi>x</mi><mo>+</mo><mi>y</mi></mrow>',
                     '<annotation encoding="application/x-tex">x_{ignored} + y</annotation></semantics>'))
  expect_equal(otext(doc), "x+y")
})

test_that("M3: mi, mn, mo and mtext are m:r with m:t", {
  doc <- omml('<mi>x</mi><mo>=</mo><mn>12</mn><mtext>and</mtext>')
  runs <- ofind(doc, ".//m:r")
  expect_gte(length(runs), 1L)
  expect_true(all(lname(runs) %in% c("rPr", "t")))
  expect_equal(otext(doc), "x=12and")
  # a number has no style
  expect_length(ofind(doc, ".//m:r[contains(m:t, '12')]/m:rPr/m:sty"), 0L)
})

test_that("M3: a single-letter mi is not upright; a multi-letter mi (a function name) is", {
  one <- omml('<mi>x</mi>')
  expect_length(ofind(one, ".//m:sty[@m:val='p']"), 0L)
  fn <- omml('<mi>cos</mi><mi>t</mi>')
  expect_length(ofind(fn, ".//m:r[contains(m:t, 'cos')]/m:rPr/m:sty[@m:val='p']"), 1L)
  expect_length(ofind(fn, ".//m:r[m:t='t']/m:rPr/m:sty"), 0L)
})

test_that("M3: mtext is normal text", {
  # m:nor alone: the schema makes it an alternative to m:scr / m:sty, and
  # that is what Word was shown to accept
  doc <- omml('<mtext>note</mtext>')
  r <- ofirst(doc, ".//m:r[contains(m:t, 'note')]")
  expect_true(is_missing_node(ofirst(r, "./m:rPr/m:sty")))
  expect_false(is_missing_node(ofirst(r, "./m:rPr/m:nor")))
})

test_that("M3: mathvariant maps to m:sty and m:scr", {
  doc <- omml(paste0('<mi mathvariant="bold">A</mi><mi mathvariant="bold-italic">B</mi>',
                     '<mi mathvariant="normal">Ω</mi>',
                     '<mi mathvariant="double-struck">R</mi><mi mathvariant="script">L</mi>',
                     '<mi mathvariant="fraktur">G</mi>'))
  run <- function(txt) ofirst(doc, sprintf(".//m:r[m:t='%s']", txt))
  expect_equal(oattr(ofirst(run("A"), "./m:rPr/m:sty"), "m:val"), "b")
  expect_equal(oattr(ofirst(run("B"), "./m:rPr/m:sty"), "m:val"), "bi")
  expect_equal(oattr(ofirst(run("Ω"), "./m:rPr/m:sty"), "m:val"), "p")
  expect_equal(oattr(ofirst(run("R"), "./m:rPr/m:scr"), "m:val"), "double-struck")
  expect_equal(oattr(ofirst(run("L"), "./m:rPr/m:scr"), "m:val"), "script")
  expect_equal(oattr(ofirst(run("G"), "./m:rPr/m:scr"), "m:val"), "fraktur")
})

test_that("M3: mspace is a space when its width is positive, else nothing", {
  expect_equal(otext(omml('<mi>a</mi><mspace width="1em"/><mi>b</mi>')), "a b")
  expect_equal(otext(omml('<mi>a</mi><mspace width="0.2222em"/><mi>b</mi>')), "a b")
  expect_equal(otext(omml('<mi>a</mi><mspace width="0em"/><mi>b</mi>')), "ab")
  expect_equal(otext(omml('<mi>a</mi><mspace width="-0.1667em"/><mi>b</mi>')), "ab")
})

test_that("M3: U+2061 is kept as a run; U+2062 and U+2063 are dropped", {
  doc <- omml('<mi>f</mi><mo>⁡</mo><mi>x</mi><mo>⁢</mo><mi>y</mi><mo>⁣</mo><mi>z</mi>')
  txt <- otext(doc)
  expect_true(grepl("⁡", txt, fixed = TRUE))
  expect_false(grepl("⁢", txt, fixed = TRUE))
  expect_false(grepl("⁣", txt, fixed = TRUE))
  expect_equal(gsub("⁡", "", txt, fixed = TRUE), "fxyz")
})

test_that("M3: mfrac is m:f with m:num and m:den", {
  doc <- omml(f_frac)
  f <- ofirst(doc, ".//m:f")
  expect_equal(lname(f)[1:3], c("fPr", "num", "den"))
  expect_equal(ptext(f, "./m:num"), "1")
  expect_equal(ptext(f, "./m:den"), "2")
  expect_length(ofind(doc, ".//m:fPr/m:type[@m:val='noBar']"), 0L)
})

test_that("M3: mfrac with linethickness 0 has no bar", {
  for (lt in c("0", "0px")) {
    doc <- omml(sprintf('<mfrac linethickness="%s"><mi>n</mi><mi>k</mi></mfrac>', lt))
    expect_equal(oattr(ofirst(doc, ".//m:f/m:fPr/m:type"), "m:val"), "noBar", info = lt)
    expect_equal(ptext(doc, ".//m:f/m:num"), "n", info = lt)
    expect_equal(ptext(doc, ".//m:f/m:den"), "k", info = lt)
  }
})

test_that("M3: msqrt is m:rad with the degree hidden and empty, and m:e", {
  doc <- omml(f_sqrt)
  rad <- ofirst(doc, ".//m:rad")
  expect_equal(oattr(ofirst(rad, "./m:radPr/m:degHide"), "m:val"), "1")
  deg <- ofirst(rad, "./m:deg")
  expect_false(is_missing_node(deg))
  expect_equal(otext(deg), "")
  expect_equal(ptext(rad, "./m:e"), "x+3")
  expect_equal(lname(rad)[-1], c("deg", "e"))
})

test_that("M3: mroot is m:rad with the second child as m:deg and the first as m:e", {
  doc <- omml(f_root)
  rad <- ofirst(doc, ".//m:rad")
  expect_equal(ptext(rad, "./m:deg"), "3")
  expect_equal(ptext(rad, "./m:e"), "y")
  expect_false(truthy(oattr(ofirst(rad, "./m:radPr/m:degHide"), "m:val")) %in% TRUE)
})

test_that("M3: msup, msub and msubsup are m:sSup, m:sSub and m:sSubSup", {
  s <- omml(f_sup)
  expect_equal(ptext(s, ".//m:sSup/m:e"), "x")
  expect_equal(ptext(s, ".//m:sSup/m:sup"), "2")
  expect_false(is_missing_node(ofirst(s, ".//m:sSup/m:sSupPr")))
  b <- omml(f_sub)
  expect_equal(ptext(b, ".//m:sSub/m:e"), "c")
  expect_equal(ptext(b, ".//m:sSub/m:sub"), "1")
  expect_false(is_missing_node(ofirst(b, ".//m:sSub/m:sSubPr")))
  ss <- omml(f_subsup)
  expect_equal(ptext(ss, ".//m:sSubSup/m:e"), "x")
  expect_equal(ptext(ss, ".//m:sSubSup/m:sub"), "i")
  expect_equal(ptext(ss, ".//m:sSubSup/m:sup"), "2")
  expect_false(is_missing_node(ofirst(ss, ".//m:sSubSup/m:sSubSupPr")))
})

test_that("M3: munderover over a large operator is m:nary with limits above and below", {
  doc <- omml(f_sum)
  nary <- ofirst(doc, ".//m:nary")
  expect_false(is_missing_node(nary))
  expect_equal(oattr(ofirst(nary, "./m:naryPr/m:chr"), "m:val"), "∑")
  expect_equal(oattr(ofirst(nary, "./m:naryPr/m:limLoc"), "m:val"), "undOvr")
  expect_equal(ptext(nary, "./m:sub"), "i=1")
  expect_equal(ptext(nary, "./m:sup"), "n")
  expect_equal(lname(nary), c("naryPr", "sub", "sup", "e"))
})

test_that("M3: the m:e of an nary is the rest of the row after the operator", {
  doc <- omml(paste0('<mrow><munderover><mo>∑</mo><mi>a</mi><mi>b</mi></munderover>',
                     '<mi>f</mi><mo>+</mo><mi>g</mi></mrow>'))
  nary <- ofirst(doc, ".//m:nary")
  expect_equal(ptext(nary, "./m:e"), "f+g")
  expect_equal(ptext(nary, "./m:sub"), "a")
  expect_equal(ptext(nary, "./m:sup"), "b")
  # nothing of the row is left outside the nary
  expect_equal(lname(ofirst(doc, "/root/m:oMath")), "nary")
  expect_equal(otext(doc), "abf+g")
})

test_that("M3: msubsup, msub and msup over a large operator are m:nary with sub/sup placement", {
  doc <- omml(paste0(f_int, '<mi>f</mi>'))
  nary <- ofirst(doc, ".//m:nary")
  expect_equal(oattr(ofirst(nary, "./m:naryPr/m:chr"), "m:val"), "∫")
  expect_equal(oattr(ofirst(nary, "./m:naryPr/m:limLoc"), "m:val"), "subSup")
  expect_equal(ptext(nary, "./m:sub"), "0")
  expect_equal(ptext(nary, "./m:sup"), "∞")
  expect_equal(ptext(nary, "./m:e"), "f")
  d <- omml('<msub><mo>∫</mo><mi>a</mi></msub>')
  expect_equal(oattr(ofirst(d, ".//m:nary/m:naryPr/m:limLoc"), "m:val"), "subSup")
  expect_true(truthy(oattr(ofirst(d, ".//m:nary/m:naryPr/m:supHide"), "m:val")))
  u <- omml('<msup><mo>∏</mo><mi>b</mi></msup>')
  expect_true(truthy(oattr(ofirst(u, ".//m:nary/m:naryPr/m:subHide"), "m:val")))
})

test_that("M3: every large operator makes an nary", {
  ops <- c("∑", "∏", "∐", "∫", "∬", "∭", "∮",
           "⋃", "⋂", "⋁", "⋀", "⨁", "⨂")
  for (op in ops) {
    doc <- omml(sprintf('<munderover><mo>%s</mo><mi>a</mi><mi>b</mi></munderover>', op))
    expect_equal(oattr(ofirst(doc, ".//m:nary/m:naryPr/m:chr"), "m:val"), op, info = op)
    sb <- omml(sprintf('<msubsup><mo>%s</mo><mi>a</mi><mi>b</mi></msubsup>', op))
    expect_equal(oattr(ofirst(sb, ".//m:nary/m:naryPr/m:limLoc"), "m:val"), "subSup", info = op)
  }
})

test_that("M3: an nary with a missing limit hides it", {
  under <- omml('<munder><mo>∑</mo><mi>i</mi></munder>')
  expect_equal(oattr(ofirst(under, ".//m:nary/m:naryPr/m:limLoc"), "m:val"), "undOvr")
  expect_equal(ptext(under, ".//m:nary/m:sub"), "i")
  expect_true(truthy(oattr(ofirst(under, ".//m:nary/m:naryPr/m:supHide"), "m:val")))
  over <- omml('<mover><mo>∑</mo><mi>n</mi></mover>')
  expect_equal(ptext(over, ".//m:nary/m:sup"), "n")
  expect_true(truthy(oattr(ofirst(over, ".//m:nary/m:naryPr/m:subHide"), "m:val")))
})

test_that("M3: a stretched brace over a base is m:groupChr on top, a label over it m:limUpp", {
  doc <- omml(f_brace_over)
  upp <- ofirst(doc, ".//m:limUpp")
  expect_false(is_missing_node(upp))
  g <- ofirst(upp, "./m:e/m:groupChr")
  expect_false(is_missing_node(g))
  expect_equal(oattr(ofirst(g, "./m:groupChrPr/m:chr"), "m:val"), "⏞")
  pos <- oattr(ofirst(g, "./m:groupChrPr/m:pos"), "m:val")
  if (is.na(pos)) pos <- oattr(ofirst(g, "./m:groupChrPr/m:chr"), "m:pos")
  expect_equal(pos, "top")
  expect_equal(ptext(g, "./m:e"), "a+b")
  expect_equal(ptext(upp, "./m:lim"), "note")
})

test_that("M3: a stretched brace under a base is m:groupChr at the bottom, a label under it m:limLow", {
  doc <- omml(f_brace_under)
  low <- ofirst(doc, ".//m:limLow")
  expect_false(is_missing_node(low))
  g <- ofirst(low, "./m:e/m:groupChr")
  expect_equal(oattr(ofirst(g, "./m:groupChrPr/m:chr"), "m:val"), "⏟")
  pos <- oattr(ofirst(g, "./m:groupChrPr/m:pos"), "m:val")
  if (is.na(pos)) pos <- oattr(ofirst(g, "./m:groupChrPr/m:chr"), "m:pos")
  expect_equal(pos, "bot")
  expect_equal(ptext(low, "./m:lim"), "sum")
})

test_that("M3: a brace with no label is m:groupChr alone, not wrapped in a limit", {
  doc <- omml('<mover><mrow><mi>a</mi><mi>b</mi></mrow><mo stretchy="true">⏞</mo></mover>')
  expect_length(ofind(doc, ".//m:groupChr"), 1L)
  expect_length(ofind(doc, ".//m:limUpp"), 0L)
  expect_equal(ptext(doc, ".//m:groupChr/m:e"), "ab")
  under <- omml('<munder><mi>q</mi><mo stretchy="true">⏟</mo></munder>')
  expect_length(ofind(under, ".//m:groupChr"), 1L)
  expect_length(ofind(under, ".//m:limLow"), 0L)
})

test_that("M3: a bar over or under a base is m:bar with its position", {
  over <- omml(f_bar)
  expect_equal(oattr(ofirst(over, ".//m:bar/m:barPr/m:pos"), "m:val"), "top")
  expect_equal(ptext(over, ".//m:bar/m:e"), "x")
  under <- omml('<munder><mi>x</mi><mo>¯</mo></munder>')
  expect_equal(oattr(ofirst(under, ".//m:bar/m:barPr/m:pos"), "m:val"), "bot")
})

test_that("M3: an accent is m:acc with its character", {
  doc <- omml(paste0('<mover accent="true"><mi>x</mi><mo>^</mo></mover><mo>+</mo>',
                     '<mover accent="true"><mi>y</mi><mo>ˉ</mo></mover><mo>+</mo>',
                     '<mover><mi>v</mi><mo>→</mo></mover>'))
  acc <- ofind(doc, ".//m:acc")
  expect_length(acc, 3L)
  expect_equal(ptext(doc, ".//m:acc/m:e"), "xyv")
  for (a in as.list(acc)) {
    expect_equal(lname(a)[1], "accPr")
    expect_true(nzchar(oattr(ofirst(a, "./m:accPr/m:chr"), "m:val")))
  }
})

test_that("M3: other munder, mover and munderover are m:limLow and m:limUpp", {
  low <- omml(f_lim)
  expect_equal(ptext(low, ".//m:limLow/m:e"), "lim⁡")
  expect_equal(ptext(low, ".//m:limLow/m:lim"), "x→0")
  expect_length(ofind(low, ".//m:nary"), 0L)
  upp <- omml(f_limup)
  expect_equal(ptext(upp, ".//m:limUpp/m:e"), "x")
  expect_equal(ptext(upp, ".//m:limUpp/m:lim"), "y")
  both <- omml('<munderover><mi>x</mi><mi>a</mi><mi>b</mi></munderover>')
  outer <- ofirst(both, ".//m:limUpp")
  expect_equal(ptext(outer, "./m:lim"), "b")
  inner <- ofirst(outer, "./m:e/m:limLow")
  expect_false(is_missing_node(inner))
  expect_equal(ptext(inner, "./m:e"), "x")
  expect_equal(ptext(inner, "./m:lim"), "a")
})

test_that("M3: a fence pair in a row is m:d with its characters and one m:e", {
  doc <- omml(f_fence)
  d <- ofirst(doc, ".//m:sSup/m:e/m:d")
  expect_false(is_missing_node(d))
  expect_equal(oattr(ofirst(d, "./m:dPr/m:begChr"), "m:val"), "(")
  expect_equal(oattr(ofirst(d, "./m:dPr/m:endChr"), "m:val"), ")")
  expect_length(ofind(d, "./m:e"), 1L)
  expect_false(is_missing_node(ofirst(d, "./m:e/m:f")))
  expect_equal(ptext(doc, ".//m:sSup/m:sup"), "n")
  # the fence characters are the fence's, not extra text
  expect_equal(otext(doc), "abn")
})

test_that("M3: a stretchy bracket without fence=true pairs too; stretchy=false parentheses do not", {
  br <- omml('<mrow><mo stretchy="true">[</mo><mi>a</mi><mo>+</mo><mi>b</mi><mo stretchy="true">]</mo></mrow>')
  d <- ofirst(br, ".//m:d")
  expect_false(is_missing_node(d))
  expect_equal(oattr(ofirst(d, "./m:dPr/m:begChr"), "m:val"), "[")
  expect_equal(oattr(ofirst(d, "./m:dPr/m:endChr"), "m:val"), "]")
  expect_equal(ptext(d, "./m:e"), "a+b")
  plain <- omml('<mi>x</mi><mo stretchy="false">(</mo><mi>t</mi><mo stretchy="false">)</mo>')
  expect_length(ofind(plain, ".//m:d"), 0L)
  expect_equal(otext(plain), "x(t)")
})

test_that("M3: a fence with the other side missing has an empty character there (cases)", {
  doc <- omml(f_cases)
  d <- ofirst(doc, ".//m:d")
  expect_false(is_missing_node(d))
  expect_equal(oattr(ofirst(d, "./m:dPr/m:begChr"), "m:val"), "{")
  expect_equal(oattr(ofirst(d, "./m:dPr/m:endChr"), "m:val"), "")
  expect_false(is_missing_node(ofirst(d, "./m:e/m:m")))
  # x = comes before the fence, in the same equation
  expect_equal(lname(ofirst(doc, "/root/m:oMath"))[length(lname(ofirst(doc, "/root/m:oMath")))], "d")
})

test_that("M3: a binomial is a fence round a fraction with no bar", {
  doc <- omml(paste0('<mrow><mo fence="true">(</mo><mfrac linethickness="0px"><mi>n</mi><mi>k</mi></mfrac>',
                     '<mo fence="true">)</mo></mrow>'))
  expect_equal(oattr(ofirst(doc, ".//m:d/m:dPr/m:begChr"), "m:val"), "(")
  expect_equal(oattr(ofirst(doc, ".//m:d/m:e/m:f/m:fPr/m:type"), "m:val"), "noBar")
})

test_that("M3: mtable is m:m with one m:mr per row and one m:e per cell", {
  doc <- omml(f_matrix)
  m <- ofirst(doc, ".//m:m")
  expect_false(is_missing_node(m))
  expect_equal(lname(m)[1], "mPr")
  expect_length(ofind(m, "./m:mr"), 2L)
  expect_length(ofind(m, "./m:mr/m:e"), 4L)
  expect_equal(ptext(m, "./m:mr[1]/m:e[1]"), "a")
  expect_equal(ptext(m, "./m:mr[1]/m:e[2]"), "b")
  expect_equal(ptext(m, "./m:mr[2]/m:e[1]"), "c")
  expect_equal(ptext(m, "./m:mr[2]/m:e[2]"), "d")
  # the matrix sits inside the fence of its parentheses
  expect_equal(oattr(ofirst(doc, ".//m:d/m:dPr/m:begChr"), "m:val"), "(")
  expect_false(is_missing_node(ofirst(doc, ".//m:d/m:e/m:m")))
})

test_that("M3: a one-column table and a table of cases keep their rows and cells", {
  doc <- omml(f_cases)
  expect_length(ofind(doc, ".//m:m/m:mr"), 2L)
  expect_length(ofind(doc, ".//m:m/m:mr/m:e"), 4L)
  expect_true(grepl("if", ptext(doc, ".//m:m/m:mr[1]/m:e[2]"), fixed = TRUE))
  one <- omml(paste0('<mtable><mtr><mtd><mi>p</mi></mtd></mtr><mtr><mtd><mi>q</mi></mtd></mtr>',
                     '<mtr><mtd><mi>r</mi></mtd></mtr></mtable>'))
  expect_length(ofind(one, ".//m:m/m:mr"), 3L)
  expect_length(ofind(one, ".//m:m/m:mr/m:e"), 3L)
})

test_that("M3: columnalign left or right becomes m:mcJc", {
  for (al in c("left", "right")) {
    doc <- omml(sprintf(paste0('<mtable columnalign="%s"><mtr><mtd><mi>a</mi></mtd></mtr>',
                               '<mtr><mtd><mi>b</mi></mtd></mtr></mtable>'), al))
    expect_true(al %in% oattr(ofind(doc, ".//m:mPr//m:mcJc"), "m:val"), info = al)
  }
})

test_that("M3: the label cell of an mlabeledtr is dropped", {
  doc <- omml(paste0('<mtable><mlabeledtr><mtd><mtext>(1)</mtext></mtd><mtd><mi>a</mi></mtd>',
                     '<mtd><mi>b</mi></mtd></mlabeledtr></mtable>'))
  expect_length(ofind(doc, ".//m:m/m:mr"), 1L)
  expect_length(ofind(doc, ".//m:m/m:mr/m:e"), 2L)
  expect_false(grepl("(1)", otext(doc), fixed = TRUE))
})

test_that("M3: an unknown element is converted as its children in a row, never dropped", {
  doc <- omml('<mi>p</mi><mmultiscripts><mi>a</mi><mi>b</mi></mmultiscripts><merror><mn>9</mn></merror>')
  expect_equal(otext(doc), "pab9")
  expect_false(grepl("mmultiscripts|merror", as.character(doc)))
})

test_that("M3: the proven formulas convert with their text", {
  cases <- list(
    list(f_sqrt, "x+3"),
    list(paste0('<mi>π</mi>', f_sup), "πx2"),
    list(paste0('<msqrt><mrow><mn>2</mn><mo>+</mo><mn>2</mn></mrow></msqrt><mo>=</mo>',
                '<msqrt><mn>4</mn></msqrt><mo>=</mo><mn>2</mn>'), "2+2=4=2"),
    list(paste0('<mi>α</mi><mi>β</mi><mi>γ</mi><mo>≤</mo>',
                '<mi mathvariant="normal">Ω</mi>'), "αβγ≤Ω"),
    list(paste0('<msqrt><mi>π</mi></msqrt>'), "π")
  )
  for (cs in cases) {
    doc <- omml(cs[[1]])
    expect_equal(otext(doc), cs[[2]], info = cs[[2]])
  }
})

# -- M3. The run properties ----------------------------------------------------------

# Every structure the table maps to, in one formula.
all_structures <- paste0(
  f_sup, f_sub, f_subsup, f_frac, f_nobar, f_sqrt, f_root, f_sum, f_int, f_lim, f_limup,
  f_brace_over, f_brace_under, f_acc, f_bar, f_fence, f_matrix,
  '<mi>cos</mi><mtext>if</mtext><mi mathvariant="bold">A</mi><mo>+</mo><mn>1</mn>')

structure_names <- c("f", "rad", "sSup", "sSub", "sSubSup", "d", "m", "nary", "acc", "bar",
                     "groupChr", "limLow", "limUpp")

test_that("M3: with rpr, every m:r has it after m:rPr (if any) and before m:t", {
  doc <- omml(all_structures, rpr = RPR)
  runs <- ofind(doc, ".//m:r")
  expect_gt(length(runs), 20L)
  for (i in seq_along(runs)) {
    kids <- oname(runs[[i]])
    expect_true(identical(kids, c("w:rPr", "m:t")) || identical(kids, c("m:rPr", "w:rPr", "m:t")),
                info = paste(i, paste(kids, collapse = " ")))
    expect_equal(oattr(ofirst(runs[[i]], "./w:rPr/w:rFonts"), "w:ascii"), "Cambria Math")
    expect_equal(oattr(ofirst(runs[[i]], "./w:rPr/w:sz"), "w:val"), "28")
  }
})

test_that("M3: with rpr, every structure's properties element ends in m:ctrlPr holding it", {
  doc <- omml(all_structures, rpr = RPR)
  for (s in structure_names) {
    nodes <- ofind(doc, sprintf(".//m:%s", s))
    expect_gt(length(nodes), 0L, label = s)
    for (n in as.list(nodes)) {
      pr <- ofirst(n, sprintf("./m:%sPr", s))
      expect_false(is_missing_node(pr), label = s)
      kids <- lname(pr)
      expect_equal(kids[length(kids)], "ctrlPr", info = s)
      expect_equal(sum(kids == "ctrlPr"), 1L, info = s)
      expect_equal(oattr(ofirst(pr, "./m:ctrlPr/w:rPr/w:rFonts"), "w:ascii"), "Cambria Math", info = s)
      expect_equal(oattr(ofirst(pr, "./m:ctrlPr/w:rPr/w:color"), "w:val"), "FF0000", info = s)
    }
  }
})

test_that("M3: a structure with no other properties still gets a properties element with ctrlPr", {
  doc <- omml(f_sup, rpr = RPR)
  pr <- ofirst(doc, ".//m:sSup/m:sSupPr")
  expect_equal(lname(pr), "ctrlPr")
  doc <- omml(f_sqrt, rpr = RPR)
  kids <- lname(ofirst(doc, ".//m:rad/m:radPr"))
  expect_equal(kids[length(kids)], "ctrlPr")
  expect_true("degHide" %in% kids)
})

test_that("M3: the order of m:rPr children and the properties' own children is kept before ctrlPr", {
  doc <- omml(f_sum, rpr = RPR)
  kids <- lname(ofirst(doc, ".//m:nary/m:naryPr"))
  expect_true(all(c("chr", "limLoc") %in% kids))
  expect_equal(kids[length(kids)], "ctrlPr")
  doc <- omml('<mtable columnalign="left"><mtr><mtd><mi>a</mi></mtd></mtr></mtable>', rpr = RPR)
  kids <- lname(ofirst(doc, ".//m:m/m:mPr"))
  expect_equal(kids[length(kids)], "ctrlPr")
})

test_that("M3: without rpr there is no w:rPr in a run, and the properties still end in ctrlPr", {
  doc <- omml(all_structures)
  expect_length(ofind(doc, ".//m:r/w:rPr"), 0L)
  for (s in structure_names) {
    for (n in as.list(ofind(doc, sprintf(".//m:%s", s)))) {
      kids <- lname(ofirst(n, sprintf("./m:%sPr", s)))
      expect_equal(kids[length(kids)], "ctrlPr", info = s)
    }
  }
})

# -- M2. The scene's run table ---------------------------------------------------------------

X2 <- mm(f_sup)

# A text run as the bridge reports one with maths.
math_run <- function(mathml, t, ...) c(text_run(t, ...), list(math = mathml))

# A text prim (free: no shape under it) of `rows`, each a list of runs.
math_text <- function(rows, anchor = "middle", x = 30, y = 40, w = 50, h = 20, ...) {
  prim_text(rows = rows, x = x, y = y, w = w, h = h, anchor = anchor, ...)
}

test_that("M2: a run with maths has the column `math` in the scene's run table, NA for the others", {
  p <- math_text(list(list(text_run("Solve: "), math_run(X2, "x2"))))
  items <- generic_items(list(p))
  rows <- texts_of(items)$text[[1]]$rows
  expect_length(rows, 1L)
  expect_true("math" %in% names(rows[[1]]))
  expect_type(rows[[1]][["math"]], "character")
  expect_equal(rows[[1]][["t"]], c("Solve: ", "x2"))
  expect_equal(is.na(rows[[1]][["math"]]), c(TRUE, FALSE))
  expect_equal(rows[[1]][["math"]][[2]], X2)
})

test_that("M2: a diagram without maths has no `math` column", {
  items <- generic_items(list(prim_text("plain", x = 30, y = 40, w = 50, h = 20)))
  rows <- texts_of(items)$text[[1]]$rows
  expect_false("math" %in% names(rows[[1]]))
})

# -- M4. Emit -------------------------------------------------------------------------------

mdoc <- function(prims, ...) quietly_expected(generic_doc(prims, ...))
paras <- function(doc) as.list(xfind(doc, "//w:txbxContent/w:p"))

test_that("M4: a row that is exactly one maths run is an m:oMathPara after w:pPr", {
  doc <- mdoc(list(math_text(list(list(math_run(X2, "x2"))))))
  ps <- paras(doc)
  expect_length(ps, 1L)
  kids <- oname(ps[[1]])
  expect_equal(kids[1], "w:pPr")
  expect_equal(kids[-1], "m:oMathPara")
  para <- ofirst(ps[[1]], "./m:oMathPara")
  expect_equal(oname(para), c("m:oMathParaPr", "m:oMath"))
  expect_false(is_missing_node(ofirst(para, "./m:oMathParaPr/m:jc")))
  expect_length(ofind(ps[[1]], "./w:r"), 0L)
  expect_equal(ptext(para, "./m:oMath/m:sSup/m:e"), "x")
  expect_equal(ptext(para, "./m:oMath/m:sSup/m:sup"), "2")
})

test_that("M4: the oMathPara's jc follows the text's alignment", {
  for (cs in list(c("start", "left"), c("middle", "center"), c("end", "right"))) {
    doc <- mdoc(list(math_text(list(list(math_run(X2, "x2"))), anchor = cs[[1]])))
    jc <- oattr(ofirst(doc, "//w:txbxContent/w:p/m:oMathPara/m:oMathParaPr/m:jc"), "m:val")
    expect_equal(jc, cs[[2]], info = cs[[1]])
  }
})

test_that("M4: a row mixing text and maths has a bare m:oMath among the w:r runs, in order", {
  p <- math_text(list(list(text_run("Solve: "), math_run(X2, "x2"), text_run(" now"))), w = 120)
  doc <- mdoc(list(p))
  ps <- paras(doc)
  expect_length(ps, 1L)
  kids <- oname(ps[[1]])
  expect_equal(kids[1], "w:pPr")
  expect_equal(kids[-1], c("w:r", "m:oMath", "w:r"))
  expect_length(ofind(ps[[1]], "./m:oMathPara"), 0L)
  expect_equal(paragraph_text(ps[[1]]), "Solve:  now")
  expect_equal(otext(ofirst(ps[[1]], "./m:oMath")), "x2")
})

test_that("M4: maths in a row of its own among text rows: each row is written as its kind", {
  p <- math_text(list(list(text_run("Title")), list(math_run(X2, "x2")), list(text_run("end"))),
                 h = 60, w = 80)
  ps <- paras(mdoc(list(p)))
  expect_length(ps, 3L)
  expect_equal(oname(ps[[1]])[-1], "w:r")
  expect_equal(oname(ps[[2]])[-1], "m:oMathPara")
  expect_equal(oname(ps[[3]])[-1], "w:r")
})

test_that("M4: text merged into a shape holds the equation too", {
  p <- math_text(list(list(math_run(X2, "x2"))), x = 40, y = 30, w = 40, h = 20)
  doc <- mdoc(list(prim_rect(20, 20, 160, 60), p))
  ps <- paras(doc)
  expect_length(ps, 1L)
  expect_length(ofind(ps[[1]], "./m:oMathPara/m:oMath"), 1L)
  expect_length(text_boxes(doc), 0L)
})

test_that("M4: the equation's run properties are Cambria Math, then the run's colour and size", {
  p <- math_text(list(list(text_run("a", color = "#FF0000", size = 20),
                           math_run(X2, "x2", color = "#FF0000", size = 20))), w = 80)
  doc <- mdoc(list(p))
  r <- ofirst(doc, "//m:oMath//m:r")
  expect_false(is_missing_node(r))
  rpr <- ofirst(r, "./w:rPr")
  fonts <- ofirst(rpr, "./w:rFonts")
  expect_equal(oattr(fonts, "w:ascii"), "Cambria Math")
  expect_equal(oattr(fonts, "w:hAnsi"), "Cambria Math")
  expect_equal(oattr(ofirst(rpr, "./w:color"), "w:val"), "FF0000")
  # 20 px at scale 1 = 15 pt = 30 half-points
  expect_equal(oattr(ofirst(rpr, "./w:sz"), "w:val"), "30")
  expect_equal(oattr(ofirst(rpr, "./w:szCs"), "w:val"), "30")
  # the same as the text run beside it
  tr <- ofirst(doc, "//w:txbxContent/w:p/w:r/w:rPr")
  expect_equal(oattr(ofirst(tr, "./w:color"), "w:val"), "FF0000")
  expect_equal(oattr(ofirst(tr, "./w:sz"), "w:val"), "30")
  # and the structure's own properties carry it
  expect_equal(oattr(ofirst(doc, "//m:sSupPr/m:ctrlPr/w:rPr/w:sz"), "w:val"), "30")
})

test_that("M4: the equation's size follows the page scale and font_scale as a text run's does", {
  p <- function() {
    math_text(list(list(text_run("a", color = "#336699", size = 20),
                        math_run(X2, "x2", color = "#336699", size = 20))), w = 80)
  }
  for (args in list(list(max_scale = 0.5), list(font_scale = 1.5),
                    list(max_scale = 0.5, font_scale = 1.5))) {
    doc <- rlang::exec(mdoc, list(p()), !!!args)
    tr <- ofirst(doc, "//w:txbxContent/w:p/w:r/w:rPr")
    er <- ofirst(doc, "//m:oMath//m:r/w:rPr")
    info <- paste(names(args), unlist(args), collapse = " ")
    expect_equal(oattr(ofirst(er, "./w:sz"), "w:val"), oattr(ofirst(tr, "./w:sz"), "w:val"), info = info)
    expect_equal(oattr(ofirst(er, "./w:szCs"), "w:val"), oattr(ofirst(tr, "./w:szCs"), "w:val"), info = info)
    expect_equal(oattr(ofirst(er, "./w:color"), "w:val"), "336699", info = info)
  }
  # the size really changes with the scale (the comparison above is not vacuous)
  half <- mdoc(list(p()), font_scale = 1.5)
  expect_equal(oattr(ofirst(half, "//m:oMath//m:r/w:rPr/w:sz"), "w:val"), "45")
})

test_that("M4: word_font_family does not apply to equations", {
  p <- math_text(list(list(text_run("a"), math_run(X2, "x2"))), w = 80)
  doc <- mdoc(list(p), word_font_family = "Segoe UI")
  expect_equal(oattr(ofirst(doc, "//m:oMath//m:r/w:rPr/w:rFonts"), "w:ascii"), "Cambria Math")
  expect_equal(oattr(ofirst(doc, "//m:oMath//m:r/w:rPr/w:rFonts"), "w:hAnsi"), "Cambria Math")
  expect_equal(oattr(ofirst(doc, "//w:txbxContent/w:p/w:r/w:rPr/w:rFonts"), "w:ascii"), "Segoe UI")
})

test_that("M4: the document XML declares the m namespace beside its others when it holds maths", {
  r <- generic_render(list(math_text(list(list(math_run(X2, "x2"))))))
  xml <- build_diagram_xml(r)$xml
  expect_true(grepl('xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"',
                    xml, fixed = TRUE))
  # beside the other declarations: in the root element's start tag
  start <- sub("^(<[^>]*>).*$", "\\1", gsub("\n", " ", xml))
  expect_true(grepl('xmlns:w="', start, fixed = TRUE))
  expect_true(grepl('xmlns:m="', start, fixed = TRUE))
  expect_s3_class(xml2::read_xml(xml), "xml_document")
})

test_that("M4: every paragraph of a text holding maths has automatic line spacing", {
  rows <- function(second) {
    list(list(text_run("Title")), list(second), list(text_run("last")))
  }
  # without maths the later rows are spaced at Mermaid's pitch (W4)
  ctl <- mdoc(list(math_text(rows(text_run("middle")), h = 60, w = 80)))
  cp <- paras(ctl)
  expect_length(cp, 3L)
  expect_equal(unname(paragraph_spacing(cp[[2]])[["rule"]]), "exact")
  # with maths, none is
  doc <- mdoc(list(math_text(rows(math_run(X2, "x2")), h = 60, w = 80)))
  ps <- paras(doc)
  expect_length(ps, 3L)
  for (i in 1:3) {
    sp <- paragraph_spacing(ps[[i]])
    expect_equal(unname(sp[["line"]]), "240", info = i)
    expect_equal(unname(sp[["rule"]]), "auto", info = i)
  }
})

test_that("M4: no character spacing is written into a formula", {
  p <- math_text(list(list(text_run("ab cd"), math_run(X2, "x2"))), w = 80)
  p$rows[[1]]$spacing <- 0.5
  for (args in list(list(), list(max_scale = 0.5))) {
    doc <- rlang::exec(mdoc, list(p), !!!args)
    expect_gt(length(ofind(doc, "//m:oMath//m:r")), 0L)
    expect_length(ofind(doc, "//m:oMath//w:spacing"), 0L)
    expect_length(ofind(doc, "//m:oMath//w:rPr/w:spacing"), 0L)
  }
})

# -- M4. Fit slack for a row holding maths ------------------------------------------------

# An ellipse (box 120 x 40, text area 84.85 wide) with a label `tw` px wide.
mf_render <- function(run, tw = 78) {
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  shape <- prim_ellipse(80, 40, 60, 20)
  shape$anc <- anc
  txt <- prim_text(rows = list(list(run)), x = 20 + (120 - tw) / 2, y = 32, w = tw, h = 16,
                   anc = anc_label(anc))
  mini_render(list(shape, txt), viewBox = c(0, 0, 160, 80),
              db = mini_db(list(db_node("X", shape = "circle", dom_id = dom, label = "Label"))))
}
mf_item <- function(render) {
  items <- build_scene(render)$items
  items[has_text(items), ]
}

test_that("M4: a row holding maths is tested with slack 1.15: 78 px fits at 1.04 and not at 1.15", {
  # plain: 78 * 1.04 = 81.1 <= 84.85, merged into the ellipse as it is
  plain <- mf_item(mf_render(text_run("Label")))
  expect_equal(nrow(plain), 1L)
  expect_false(plain[["freeform"]])
  expect_equal(plain$text[[1]]$placement, "centre")
  # with maths: 78 * 1.15 = 89.7 > 84.85, but fits the box (120): a freeform
  it <- mf_item(mf_render(math_run(X2, "x2")))
  expect_equal(nrow(it), 1L)
  expect_true(it[["freeform"]])
  # and a formula that is narrow enough still merges as it is: 70 * 1.15 = 80.5
  fits <- mf_item(mf_render(math_run(X2, "x2"), tw = 70))
  expect_false(fits[["freeform"]])
})

test_that("M4: a mixed row counts too, and the slack is 1.15 times font_scale", {
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  mk <- function(runs) {
    shape <- prim_ellipse(80, 40, 60, 20)
    shape$anc <- anc
    txt <- prim_text(rows = list(runs), x = 41, y = 32, w = 78, h = 16, anc = anc_label(anc))
    mini_render(list(shape, txt), viewBox = c(0, 0, 160, 80),
                db = mini_db(list(db_node("X", shape = "circle", dom_id = dom, label = "Label"))))
  }
  mixed <- mf_item(mk(list(text_run("a "), math_run(X2, "x2"))))
  expect_true(mixed[["freeform"]])
  # a text row without maths is not affected by a maths row elsewhere
  expect_false(mf_item(mk(list(text_run("a "), text_run("b"))))[["freeform"]])
  # slack 1.15 * font_scale: 70 * 1.15 * 0.9 = 72.5 fits; 70 * 1.15 * 1.2 = 96.6 does not
  fs <- function(scale, tw = 70) {
    shape <- prim_ellipse(80, 40, 60, 20)
    shape$anc <- anc
    txt <- prim_text(rows = list(list(math_run(X2, "x2"))), x = 20 + (120 - tw) / 2, y = 32,
                     w = tw, h = 16, anc = anc_label(anc))
    rr <- mini_render(list(shape, txt), viewBox = c(0, 0, 160, 80),
                      db = mini_db(list(db_node("X", shape = "circle", dom_id = dom, label = "Label"))))
    build_scene(rr, text_slack = text_slack(NULL, scale))$items
  }
  expect_false(fs(0.9)[has_text(fs(0.9)), ][["freeform"]])
  expect_true(fs(1.2)[has_text(fs(1.2)), ][["freeform"]])
})

# -- M4. The free text box of a formula --------------------------------------------------

# One free text, 50 x 20 at (30, 40), slack 1.15 in force (a font override).
mfree <- function(anchor, run = math_run(X2, "x2"), ...) {
  p <- math_text(list(list(run)), anchor = anchor)
  mdoc(list(p), word_font_family = "Segoe UI", ...)
}
cfree <- function(anchor, ...) {
  p <- prim_text("Free", x = 30, y = 40, w = 50, h = 20, anchor = anchor)
  mdoc(list(p), word_font_family = "Segoe UI", ...)
}

test_that("M4: a free text box holding maths is 1.3 times taller about its own centre", {
  for (anchor in c("start", "middle", "end")) {
    ctl <- abs_box(the_wsp(cfree(anchor)))
    b <- abs_box(the_wsp(mfree(anchor)))
    expect_near(b[["h"]], 1.3 * ctl[["h"]], tol = 2, info = anchor)
    expect_near(b[["y"]] + b[["h"]] / 2, ctl[["y"]] + ctl[["h"]] / 2, tol = 2, info = anchor)
  }
})

test_that("M4: a centred or right-aligned free box of maths is widened as X3 does, wrapped", {
  # 50 * 1.15 * 1.25 + 4 = 75.875 px
  ctl <- abs_box(the_wsp(cfree("start")))
  s <- the_wsp(mfree("middle"))
  b <- abs_box(s)
  expect_near(b[["w"]], 75.875 * 9525, tol = 3)
  expect_near(b[["x"]] + b[["w"]] / 2, ctl[["x"]] + ctl[["w"]] / 2, tol = 3)
  expect_equal(body_pr(s)[["wrap"]], "square")
  expect_equal(xattr(xfirst(s, "./wps:cNvSpPr"), "txBox"), "1")
  s <- the_wsp(mfree("end"))
  b <- abs_box(s)
  expect_near(b[["w"]], 75.875 * 9525, tol = 3)
  expect_near(b[["x"]] + b[["w"]], ctl[["x"]] + ctl[["w"]], tol = 3)
})

test_that("M4: a left-aligned free box of maths is widened to the right and keeps wrap=none", {
  ctl <- abs_box(the_wsp(cfree("start")))
  s <- the_wsp(mfree("start"))
  b <- abs_box(s)
  expect_near(b[["x"]], ctl[["x"]], tol = 3)
  expect_near(b[["w"]], 75.875 * 9525, tol = 3)
  expect_equal(body_pr(s)[["wrap"]], "none")
  expect_equal(xattr(xfirst(s, "./wps:cNvSpPr"), "txBox"), "1")
})

test_that("M4: a free box holding text and maths is written taller too; plain text is not", {
  ctl <- abs_box(the_wsp(cfree("start")))
  p <- math_text(list(list(text_run("a "), math_run(X2, "x2"))), anchor = "start")
  b <- abs_box(the_wsp(mdoc(list(p), word_font_family = "Segoe UI")))
  expect_near(b[["h"]], 1.3 * ctl[["h"]], tol = 2)
  expect_near(ctl[["h"]], 20 * 9525, tol = 2)
})

# -- M4. Maths that Word cannot be given ------------------------------------------------------

collect_unsupported <- function(render, ...) {
  seen <- rlang::env(n = 0L, tags = character(), msg = character())
  doc <- withCallingHandlers(
    build_diagram_xml(render, ...),
    mermaid2drawml_small_text = function(c) rlang::cnd_muffle(c),
    mermaid2drawml_unsupported = function(c) {
      seen$n <- seen$n + 1L
      seen$tags <- c(seen$tags, c$tags)
      seen$msg <- c(seen$msg, conditionMessage(c))
      rlang::cnd_muffle(c)
    })
  list(doc = dml_doc(doc$xml), seen = seen)
}

test_that("M4: broken MathML is written as ordinary text with one unsupported warning naming maths", {
  p <- math_text(list(list(text_run("Solve: "), math_run("<math><mi>x</mi>", "x+y"))), w = 120)
  res <- collect_unsupported(generic_render(list(p)))
  expect_equal(res$seen$n, 1L)
  expect_match(paste(c(res$seen$tags, res$seen$msg), collapse = " "), "math", ignore.case = TRUE)
  ps <- paras(res$doc)
  expect_length(ps, 1L)
  expect_length(ofind(res$doc, "//m:oMath | //m:oMathPara"), 0L)
  expect_equal(paragraph_text(ps[[1]]), "Solve: x+y")
})

test_that("M4: a root that is not `math` falls back to text; a row of it alone is a plain paragraph", {
  p <- math_text(list(list(math_run("<mrow><mi>x</mi></mrow>", "x"))))
  res <- collect_unsupported(generic_render(list(p)))
  expect_equal(res$seen$n, 1L)
  expect_length(ofind(res$doc, "//m:oMath | //m:oMathPara"), 0L)
  expect_equal(all_paragraph_texts(res$doc), "x")
  expect_equal(oname(paras(res$doc)[[1]])[-1], "w:r")
})

test_that("M4: several broken formulas in one diagram raise the warning once", {
  p1 <- math_text(list(list(math_run("<math><mi>x</mi>", "a"))), y = 10)
  p2 <- math_text(list(list(math_run("not xml at all", "b"))), y = 50)
  res <- collect_unsupported(generic_render(list(p1, p2)))
  expect_equal(res$seen$n, 1L)
  expect_equal(sort(all_paragraph_texts(res$doc)), c("a", "b"))
})

test_that("M4: good maths raises no unsupported warning", {
  res <- collect_unsupported(generic_render(list(math_text(list(list(math_run(X2, "x2")))))))
  expect_equal(res$seen$n, 0L)
})

# -- N1. The pinned package list -------------------------------------------------------------

n1_pins <- function() {
  jsonlite::fromJSON(system.file("node", "package.json", package = "mermaid2drawml"))$dependencies
}

test_that("N1: package.json pins the logos icon pack and the tidy-tree layout", {
  pins <- n1_pins()
  expect_true("@iconify-json/logos" %in% names(pins))
  expect_true("@mermaid-js/layout-tidy-tree" %in% names(pins))
  expect_match(pins[["@iconify-json/logos"]], "^[0-9]+\\.[0-9]+\\.[0-9]+$")
  expect_match(pins[["@mermaid-js/layout-tidy-tree"]], "^[0-9]+\\.[0-9]+\\.[0-9]+")
  # the packs already pinned stay
  expect_true(all(c("mermaid", "@mermaid-js/mermaid-cli", "@iconify-json/fa6-solid") %in% names(pins)))
})

test_that("N1: the required-package table lists both new packages", {
  pkgs <- .node_packages(withr::local_tempdir())
  expect_true(all(c("@iconify-json/logos", "@mermaid-js/layout-tidy-tree") %in% pkgs$package))
})

# A Node directory with every pinned package installed except `missing`.
n1_dir <- function(missing = character(), env = parent.frame()) {
  dir <- withr::local_tempdir(.local_envir = env)
  pins <- n1_pins()
  for (pkg in setdiff(names(pins), missing)) {
    d <- file.path(dir, "node_modules", pkg)
    dir.create(d, recursive = TRUE, showWarnings = FALSE)
    writeLines(sprintf('{"name": "%s", "version": "%s"}', pkg, pins[[pkg]]),
               file.path(d, "package.json"))
  }
  testthat::local_mocked_bindings(
    .node_dir = function() dir,
    check_node = function() invisible("node"),
    .env = env
  )
  dir
}

test_that("N1: a Node directory without the logos pack fails the check, naming it", {
  n1_dir(missing = "@iconify-json/logos")
  expect_error(check_mermaid2drawml(), class = "mermaid2drawml_setup",
               regexp = "@iconify-json/logos", fixed = TRUE)
})

test_that("N1: a Node directory without the tidy-tree layout fails the check, naming it", {
  n1_dir(missing = "@mermaid-js/layout-tidy-tree")
  expect_error(check_mermaid2drawml(), class = "mermaid2drawml_setup",
               regexp = "@mermaid-js/layout-tidy-tree", fixed = TRUE)
})

test_that("N1: a directory with every pinned package passes the check", {
  n1_dir()
  expect_no_error(check_mermaid2drawml())
})

# -- M5. A text with maths is never tight ------------------------------------------------
#
# Interface readings (the spec leaves them open):
#   - The tight case is built as W2's tests build one: a node X (db shape
#     "squareRect") drawn as a filled, stroked rect, with its label prim
#     (anc_label) the same width as the rect: 120 px in a 120 px rect. Without
#     maths that is tight (the row without slack, 120, is within the tight
#     limit; wrap="none"); with maths, 120 * 1.15 = 138 > 120 so it is not
#     wrapped either, and M5 makes it free instead of tight.
#   - "Kept apart" is read as W2's "text too wide for the whole box" test
#     reads it: the scene has a shape item with no text (label "") and a text
#     item with placement "free", both with the same non-NA `parent`; in the
#     XML there are two wps:wsp, the figure with no wps:txbx and no w:p, the
#     text box a txBox="1" shape, both children of the same wpg:grpSp.
#   - The figure keeps what it had: the shape's name (compared with the name
#     the same figure has when a plain label is too wide for it), geometry,
#     fill colour and line colour. "No fill and no line" for the text box is
#     read as no a:solidFill (or other paint) in its spPr fill slot and in
#     a:ln; an a:noFill or no a:ln at all are both accepted.
#   - The text box's width is X3's, 120 * 1.15 * 1.25 + 4 = 176.5 px about the
#     rect's centre; its height is M4's, 1.3 times the text prim's own box
#     height (the row box), about the rect's centre. Tests run with
#     `word_font_family = "Segoe UI"` as the M4 free-box tests do, so that
#     the slack in force is 1.15 under either reading.
#   - The text box's own name is not asserted (the spec does not say it).
#   - Positions are in EMU through every enclosing group (abs_box()), with a
#     tolerance of a tenth of a pixel.

m5_render <- function(rows, box = c(20, 20, 120, 24), tw = box[[3]], th = box[[4]],
                      fill = "#FFEEAA", stroke = "#112233", shape = "squareRect") {
  dom <- "flowchart-X-0"
  anc <- anc_node(dom, id = "X")
  fig <- prim_rect(box[[1]], box[[2]], box[[3]], box[[4]], fill = fill, stroke = stroke)
  fig$anc <- anc
  txt <- prim_text(rows = rows, x = box[[1]] + (box[[3]] - tw) / 2,
                   y = box[[2]] + (box[[4]] - th) / 2, w = tw, h = th, anc = anc_label(anc))
  mini_render(list(fig, txt), viewBox = c(0, 0, 2 * box[[1]] + box[[3]], 2 * box[[2]] + box[[4]]),
              db = mini_db(list(db_node("X", shape = shape, dom_id = dom, label = "Label"))))
}
m5_doc <- function(..., word_font_family = "Segoe UI") {
  quietly_expected(dml_doc(build_diagram_xml(m5_render(...),
                                             word_font_family = word_font_family)$xml))
}

# The figure (the wps:wsp with no text body) and the text box of a document
# whose text was kept apart; fails when the document is not shaped like that.
m5_parts <- function(doc) {
  shapes <- all_wsp(doc)
  expect_length(shapes, 2L)
  boxes <- text_boxes(doc)
  expect_length(boxes, 1L)
  fig <- purrr::detect(as.list(shapes), function(s) is_missing_node(xfirst(s, "./wps:txbx")))
  expect_false(is.null(fig))
  list(fig = fig, box = boxes[[1]])
}

px <- 9525
tol <- px / 10

# What every kept-apart text must satisfy: the figure is the rect's exact box,
# fill and line with no text; the text box is a transparent, square-wrapped
# box about the rect's centre, wider (X3) and taller (M4) than the rect.
expect_kept_apart <- function(doc, rect, box_h, ctl_name) {
  p <- m5_parts(doc)
  fig <- p$fig
  box <- p$box
  # the figure: exact box, no text at all, fill and line kept
  fb <- abs_box(fig)
  expect_near(unname(fb[["x"]]), rect[[1]] * px, tol = tol)
  expect_near(unname(fb[["y"]]), rect[[2]] * px, tol = tol)
  expect_near(unname(fb[["w"]]), rect[[3]] * px, tol = tol)
  expect_near(unname(fb[["h"]]), rect[[4]] * px, tol = tol)
  expect_length(xfind(fig, ".//w:p"), 0L)
  expect_length(ofind(fig, ".//m:oMath"), 0L)
  expect_false(is_missing_node(xfirst(fig, "./wps:bodyPr")))
  expect_equal(xattr(xfirst(fig, "./wps:spPr/a:solidFill/a:srgbClr"), "val"), "FFEEAA")
  expect_equal(xattr(xfirst(fig, "./wps:spPr/a:ln/a:solidFill/a:srgbClr"), "val"), "112233")
  expect_equal(shape_name(fig), ctl_name)
  # the text box: a text box, wrapped, no fill, no line, no autofit
  expect_equal(xattr(xfirst(box, "./wps:cNvSpPr"), "txBox"), "1")
  expect_equal(body_pr(box)[["wrap"]], "square")
  expect_false(is_missing_node(xfirst(body_pr_node(box), "./a:noAutofit")))
  expect_true(is_missing_node(xfirst(box, "./wps:spPr/a:solidFill")))
  expect_true(is_missing_node(xfirst(box, "./wps:spPr/a:gradFill")))
  expect_true(is_missing_node(xfirst(box, "./wps:spPr/a:ln/a:solidFill")))
  # centred on the rect's centre, wider (X3) and taller (M4) than the rect
  bb <- abs_box(box)
  cx <- (rect[[1]] + rect[[3]] / 2) * px
  cy <- (rect[[2]] + rect[[4]] / 2) * px
  expect_near(unname(bb[["x"]] + bb[["w"]] / 2), cx, tol = tol)
  expect_near(unname(bb[["y"]] + bb[["h"]] / 2), cy, tol = tol)
  expect_near(unname(bb[["w"]]), (rect[[3]] * 1.15 * 1.25 + 4) * px, tol = tol)
  expect_near(unname(bb[["h"]]), 1.3 * box_h * px, tol = tol)
  expect_gt(unname(bb[["w"]]), rect[[3]] * px)
  expect_gt(unname(bb[["h"]]), rect[[4]] * px)
  # grouped with the figure
  expect_equal(xml2::xml_path(xml2::xml_parent(box)), xml2::xml_path(xml2::xml_parent(fig)))
  expect_equal(xml2::xml_name(xml2::xml_parent(box)), "grpSp")
  p
}

# The name the figure has when a plain label is too wide for it (the existing
# separated-label case).
m5_ctl_name <- function(box = c(20, 20, 120, 24), th = box[[4]]) {
  doc <- m5_doc(list(list(text_run("Label"))), box = box, tw = 1.15 * box[[3]], th = th)
  shape_name(m5_parts(doc)$fig)
}

test_that("M5: a one-row maths text that would be tight is kept apart from its rect", {
  # rect 120 x 24 at (20, 20), centre (80, 32); the row box is the same.
  # Before: one shape holding the text, wrap="none" (120 <= 120, tight).
  # Now: the rect without text; the text box is 120 * 1.15 * 1.25 + 4 = 176.5
  # px wide and 1.3 * 24 = 31.2 px tall, centred on (80, 32).
  rows <- list(list(math_run(X2, "x2")))
  doc <- m5_doc(rows)
  p <- expect_kept_apart(doc, c(20, 20, 120, 24), box_h = 24, ctl_name = m5_ctl_name())
  # the equation is in the text box and nowhere else
  expect_length(ofind(p$box, ".//m:oMath"), 1L)
  expect_length(ofind(doc, "//m:oMath"), 1L)
  expect_equal(otext(p$box), "x2")
  # the scene
  items <- build_scene(m5_render(rows))$items
  tx <- texts_of(items)
  expect_equal(nrow(tx), 1L)
  expect_equal(tx$text[[1]]$placement, "free")
  expect_true("math" %in% names(tx$text[[1]]$rows[[1]]))
  expect_false(is.na(tx$text[[1]]$rows[[1]][["math"]][[1]]))
  sh <- shapes_of(items)
  expect_equal(nrow(sh), 1L)
  expect_false(any(has_text(sh)))
  expect_equal(sh$label, "")
  expect_false(is.na(tx$parent))
  expect_equal(tx$parent, sh$parent)
})

test_that("M5: a two-row text, one text row and one maths row, is kept apart with both rows", {
  # rect 120 x 40 at (20, 20), centre (80, 40); the rows' box is 120 x 40.
  # Text box: 176.5 px wide, 1.3 * 40 = 52 px tall, centred on (80, 40).
  rows <- list(list(text_run("Note")), list(math_run(X2, "x2")))
  doc <- m5_doc(rows, box = c(20, 20, 120, 40))
  p <- expect_kept_apart(doc, c(20, 20, 120, 40), box_h = 40,
                         ctl_name = m5_ctl_name(c(20, 20, 120, 40)))
  ps <- as.list(xfind(p$box, ".//w:txbxContent/w:p"))
  expect_length(ps, 2L)
  expect_equal(paragraph_text(ps[[1]]), "Note")
  expect_length(ofind(ps[[1]], ".//m:oMath"), 0L)
  expect_length(ofind(ps[[2]], "./m:oMathPara/m:oMath"), 1L)
  expect_equal(otext(ps[[2]]), "x2")
  expect_length(ofind(doc, "//m:oMath"), 1L)
  # the scene: one free text of two rows
  items <- build_scene(m5_render(rows, box = c(20, 20, 120, 40)))$items
  tx <- texts_of(items)
  expect_equal(nrow(tx), 1L)
  expect_equal(tx$text[[1]]$placement, "free")
  expect_length(tx$text[[1]]$rows, 2L)
  expect_false(any(has_text(shapes_of(items))))
})

test_that("M5: a row mixing text and an inline formula is kept apart too", {
  # rect 120 x 24 at (20, 20); the same numbers as the one-row case
  rows <- list(list(text_run("a "), math_run(X2, "x2")))
  doc <- m5_doc(rows)
  p <- expect_kept_apart(doc, c(20, 20, 120, 24), box_h = 24, ctl_name = m5_ctl_name())
  ps <- as.list(xfind(p$box, ".//w:txbxContent/w:p"))
  expect_length(ps, 1L)
  expect_equal(oname(ps[[1]])[-1], c("w:r", "m:oMath"))
  expect_equal(paragraph_text(ps[[1]]), "a ")
  expect_equal(otext(ps[[1]]), "x2")
  expect_length(ofind(doc, "//m:oMath"), 1L)
})

test_that("M5: guard: the same tight rect with a text without maths stays one shape, wrap=none", {
  doc <- m5_doc(list(list(text_run("Label"))), word_font_family = NULL)
  s <- the_wsp(doc)
  expect_false(is_missing_node(xfirst(s, "./wps:txbx")))
  expect_equal(body_pr(s)[["wrap"]], "none")
  expect_equal(shape_paragraph_texts(s), "Label")
  expect_length(text_boxes(doc), 0L)
  expect_near(unname(shape_ext(s)), c(120, 24) * px, tol = tol)
  items <- build_scene(m5_render(list(list(text_run("Label")))))$items
  expect_equal(nrow(texts_of(items)), 0L)
  expect_false(items[has_text(items), ]$text[[1]]$wrap)
})

test_that("M5: guard: a maths text that fits a roomy shape stays in it, wrapped", {
  # rect 200 x 40; the row is 100 wide: 100 * 1.15 = 115 << 200
  rows <- list(list(math_run(X2, "x2")))
  doc <- m5_doc(rows, box = c(20, 20, 200, 40), tw = 100, th = 16)
  s <- the_wsp(doc)
  expect_equal(body_pr(s)[["wrap"]], "square")
  expect_length(text_boxes(doc), 0L)
  expect_length(ofind(s, ".//w:txbxContent/w:p/m:oMathPara/m:oMath"), 1L)
  expect_near(unname(shape_ext(s)), c(200, 40) * px, tol = tol)
  items <- build_scene(m5_render(rows, box = c(20, 20, 200, 40), tw = 100, th = 16))$items
  expect_equal(nrow(texts_of(items)), 0L)
  expect_true(items[has_text(items), ]$text[[1]]$wrap)
})

test_that("M5: guard: a free maths text stays one free text box", {
  doc <- mdoc(list(math_text(list(list(math_run(X2, "x2"))))), word_font_family = "Segoe UI")
  s <- the_wsp(doc)
  expect_equal(xattr(xfirst(s, "./wps:cNvSpPr"), "txBox"), "1")
  expect_equal(body_pr(s)[["wrap"]], "square")
  expect_length(text_boxes(doc), 1L)
  expect_length(ofind(s, ".//m:oMath"), 1L)
})
