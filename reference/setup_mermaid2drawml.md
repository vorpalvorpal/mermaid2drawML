# Set up Node.js dependencies for mermaid2drawml

Installs the Node.js packages that render Mermaid diagrams. Run it once
after installing the R package, and again after every update of it: each
version pins its own Node.js packages, and rendering stops with an error
until the installed ones match. Node.js (\>= 18) and npm must be on
`PATH`.

## Usage

``` r
setup_mermaid2drawml(upgrade = FALSE)
```

## Arguments

- upgrade:

  Logical. If `TRUE`, passes `--prefer-online` to npm to force fresh
  downloads. Default `FALSE`.

## Value

Invisibly, the path to the Node directory.

## Details

The packages, at the versions pinned in the package's
`inst/node/package.json`, are installed into a user-local directory
(`tools::R_user_dir("mermaid2drawml", "data")`):

- `@mermaid-js/mermaid-cli`, which brings Puppeteer and its Chromium
  (about 150 MB);

- `mermaid`, the diagram library itself;

- the Font Awesome 6 icon packs `@iconify-json/fa6-solid`,
  `@iconify-json/fa6-regular` and `@iconify-json/fa6-brands`, which draw
  the `fa:`, `fas:`, `far:` and `fab:` icons a diagram names;

- `@iconify-json/logos`, the logo icon pack, which draws `logos:` icons
  such as `logos:aws-lambda` in an architecture diagram;

- `@mermaid-js/layout-tidy-tree`, the tidy-tree layout, which lays a
  mindmap out as a tidy tree when its front matter says
  `layout: tidy-tree`.
