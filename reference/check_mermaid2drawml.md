# Check that mermaid2drawml's Node.js setup is complete

Verifies that Node.js is available and that the installed Node packages
(Mermaid, mermaid-cli, the icon packs and the tidy-tree layout; see
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md))
are the versions pinned by this version of mermaid2drawml, which is not
the case after an update of the R package until
[`setup_mermaid2drawml()`](https://vorpalvorpal.github.io/mermaid2drawML/reference/setup_mermaid2drawml.md)
is run again. Rendering functions call it for you; a passing check is
remembered for the session.

## Usage

``` r
check_mermaid2drawml()
```

## Value

Invisibly, `TRUE`. Raises an error of class `mermaid2drawml_setup` when
something is missing or out of date.
