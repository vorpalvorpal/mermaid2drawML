# Render Mermaid diagrams in a headless browser

Runs the package's Node bridge (`inst/node/mermaid_bridge.js`), which
has Mermaid draw the diagram in headless Chrome and reports what the
browser drew: positioned shapes with computed paint, laid-out text and
Mermaid's own node and edge data. The bridge is run from the installed
package, so it always matches the R code reading its output.

## Usage

``` r
render_mermaid(mermaid_code, timeout = 120L, config = NULL, svg = FALSE)
```

## Arguments

- mermaid_code:

  Mermaid source: a character vector, whose lines are joined with
  newlines into one diagram; or a list of such vectors, each rendered as
  its own diagram in one run of the bridge.

- timeout:

  Seconds each diagram may take, per diagram, Node and Chrome start-up
  included; Chrome can be slow to start the first time. The bridge is
  given this less a start-up allowance (never under 5 seconds) as its
  own limit for each page. A list of diagrams shares one run of the
  bridge, which is allowed the number of diagrams times `timeout`.

- config:

  `NULL`, or a named list of Mermaid configuration (for example
  `list(theme = "forest")`), written as JSON and given to the bridge.

- svg:

  Logical. `TRUE` also returns the SVG text Mermaid drew, in the `svg`
  field, to look at when a conversion seems wrong. Default `FALSE`: the
  conversion never needs it, and it can be large.

## Value

For a character vector, an object of class `mermaid_render`: a list with
`type`, `role`, `viewBox` (numeric, length 4), `title`, `desc`, `svg`
(`NULL` unless `svg = TRUE`), `prims` (the drawn primitives), `markers`
(the line-end markers the primitives use, by id), `db` (Mermaid's node
and edge data, or `NULL`) and `mermaid` (the Mermaid version). For a
list, a list of the same length holding one `mermaid_render` per
diagram, in order; a diagram that failed holds the error condition it
would have raised on its own instead.

## Details

Starting Node and Chrome is most of the time a render takes, so several
diagrams are best rendered in one call: give `mermaid_code` as a list.

## Errors

A diagram Mermaid cannot parse or draw is an error of class
`mermaid2drawml_syntax_error`, with Mermaid's own message in its
`mermaid_message` field; a render that runs out of time is
`mermaid2drawml_timeout`, with the `timeout` (seconds) in its field of
that name; any other failure of the bridge or the browser is
`mermaid2drawml_render_error`. With a list, a failure of the whole run
(Node or Chrome failing, the run timing out) is still raised.
