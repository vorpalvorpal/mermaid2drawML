#!/usr/bin/env node
// mermaid_bridge.js: render Mermaid diagrams in headless Chrome and report
// what the browser drew, so that R never has to guess styles, transforms or
// shape identity from SVG text. ES module ("type": "module" in package.json).
//
// Usage
//   node mermaid_bridge.js [--config <config.json>] [--timeout <ms>] [--svg] <in1.mmd> [<in2.mmd> ...]
//
//   Dependencies (puppeteer, mermaid, @mermaid-js/mermaid-cli and
//   @mermaid-js/mermaid-zenuml) are found under $M2D_NODE_DIR/node_modules, or
//   next to this script when M2D_NODE_DIR is unset. Chrome comes from
//   $PUPPETEER_EXECUTABLE_PATH, else puppeteer's own. --config names a JSON
//   object spread into mermaid.initialize({ startOnLoad: false, ...config }).
//   --timeout limits the work on each diagram (default 60000 ms). --svg adds
//   Mermaid's svg text to each successful result.
//   One browser for all inputs, one fresh 1600x1200 page (scale 1) per input,
//   so no diagram's output depends on the others. Each page loads the Mermaid
//   bundle once (mermaid.min.js when present), and the zenuml plugin only for
//   a diagram whose text starts with "zenuml" (after front matter, directives
//   and comments).
//   Layouts: ELK (from mermaid-cli) and, when @mermaid-js/layout-tidy-tree is
//   installed, tidy-tree (imported into the page for a diagram that names it).
//   Icon packs: every node_modules/@iconify-json/<name> package is registered
//   with Mermaid before rendering, loaded only when a diagram uses it:
//   fa6-solid as "fa" and "fas", fa6-regular as "far", fa6-brands as "fab",
//   any other pack as "<name>".
//
//   stdout: a JSON array, one result per input, in input order; nothing else.
//   Exit 0 whenever the browser ran (failed diagrams say so in their result);
//   2 for bad arguments or unreadable inputs, 1 for missing dependencies or a
//   browser failure, with a message on stderr.
//
// Result (bridge contract 4)
//   failure: { ok: false, error: { message, kind } }, kind "syntax" (Mermaid
//            could not parse or draw the diagram; never Mermaid's error
//            picture), "timeout" ("timed out after 60 s") or "bridge"
//            (anything else).
//   success: { ok: true, bridge: 4, mermaid: "<version>", type, role,
//              viewBox: [x, y, w, h], title, desc, svg (only with --svg),
//              prims, markers, db }
//     type     the type of the diagram Mermaid rendered
//     role     the root svg's aria-roledescription
//     title, desc  text of the root <title>/<desc> (accTitle/accDescr) or null
//     db       { nodes, edges }: JSON-safe copy of the rendered diagram's
//              db.getData(), or null when its db has no getData. It is the db
//              of the render itself, so node domIds and random ids match the
//              ids in the svg.
//     markers  { "<marker id>": { viewBox: [x, y, w, h] | null, refX, refY,
//              w, h (markerWidth/Height, default 3), units ("strokeWidth" |
//              "userSpaceOnUse"), orient ("auto" | "auto-start-reverse" | degrees),
//              prims: [shape prims] } }, only for markers some prim refers to.
//              A marker prim has kind, tag, cls, geom, m, bbox, fill, fill_a,
//              fill_approx, fill_grad?, stroke, stroke_a, stroke_approx,
//              stroke_grad?, stroke_w, dash; m, bbox and gradient points are in
//              marker content coordinates (only transforms inside the marker
//              are composed) and stroke_w is in those units. A paint of
//              context-fill / context-stroke is the string "context".
//   All coordinates are in the root svg's user space, after every transform.
//   Ids have the render id prefix ("m2d_" / "m2d-") removed. Numbers are
//   rounded: coordinates 3 dp, matrix a-d 6 dp, alphas and gradient offsets 4 dp.
//
// Prims: one per drawn element, in paint (document) order. Nothing from defs,
// marker, clipPath, mask, symbol, pattern, style, title, desc, metadata; no
// display:none, non-visible, zero-opacity, unpainted or zero-size element.
//   every prim  i, kind ("rect" | "ellipse" | "line" | "poly" | "path" |
//               "text" | "image" | "other"), tag, id, cls, data {data-* attrs},
//               n (DOM serial: index in document order among all elements
//               under the root svg, root = 0; unique per element; HTML inside
//               foreignObjects counts), anc [{ n, id, cls, data?, href?,
//               unit? }] (g/a/svg/switch ancestors, outermost first, root
//               excluded; unnamed ones carry n alone, with id and cls empty),
//               bbox [x, y, w, h], unit? (see Units)
//   shapes      m [a, b, c, d, e, f] (own user space -> root),
//               geom: rect {x, y, w, h, rx, ry} | ellipse {cx, cy, rx, ry} |
//                     line {x1, y1, x2, y2} | poly {points, closed} | path {d},
//               fill "#RRGGBB" | null, fill_a, fill_approx (paint server),
//               fill_grad?, fill_rule ("nonzero" | "evenodd", the computed
//               fill-rule; only on a prim with a fill), stroke, stroke_a, stroke_approx (paint server),
//               stroke_grad?, stroke_w (root units), dash [..] | null (dash,
//               gap, dash, gap, ... in root units), cap ("butt" | "round" |
//               "square", the computed stroke-linecap), join ("miter" |
//               "round" | "bevel"; miter-clip and arcs count as "miter") and
//               miter_limit (the computed stroke-miterlimit; 4 by default),
//               marker_start, marker_end (marker ids) | null, inline?.
//               fill_a / stroke_a include fill-/stroke-opacity and the opacity
//               of the element and its ancestors.
//               Gradients: a fill or stroke that is a linearGradient or
//               radialGradient keeps its first stop's colour in fill / stroke
//               (approx true) and adds fill_grad / stroke_grad:
//                 { type: "linear", p1: [x, y], p2: [x, y], stops }
//                 { type: "radial", c: [x, y], r, stops }
//               with points in root user space (gradientUnits,
//               gradientTransform, href inheritance and the element's matrix
//               resolved; r is the mean of the circle's two radii there) and
//               stops [{ o (0-1, ascending), c "#RRGGBB", a }], a including
//               the paint's opacity as fill_a does. Patterns: approx only.
//               inline: true on shapes drawn inside a nested <svg>: an icon
//               in an HTML label, or an icon node's icon. They are part of a
//               label or icon, not a unit's outline.
//               When the element or an ancestor has a computed filter that is
//               exactly one brightness(v), fill and stroke colours (gradient
//               stops and HTML box colours too) are multiplied by the product
//               of the v, clamped; alphas and text colours are untouched.
//               HTML boxes with a background inside a foreignObject are rect
//               prims with html: true and identity m, placed just before that
//               foreignObject's other prims. A block-level element gives one
//               box; an inline element (display: inline) paints only on its
//               own line fragments, so it gives one box per client rect with
//               a size, and none when it holds only a block.
//   text        html (foreignObject or SVG <text>), anchor ("start" |
//               "middle" | "end"), rot (degrees, clockwise), bbox, rows
//               [{ bbox, runs: [{ t, bold, italic, underline, color, alpha,
//               size, family, font, spacing? }], spacing? }]. A run's spacing
//               is on a run of one space that stands for a gap the browser
//               left between two words, wider than the font's space by more
//               than 1 px (an icon between words): the px the gap exceeds
//               the space by; the words either side are runs of their own.
//               A row's spacing is px per gap
//               between the row's characters, negative when squeezed, for an
//               SVG text whose textLength makes the browser change the gaps
//               (lengthAdjust "spacing", the default): (drawn length -
//               natural length) / (characters - 1). Rows without textLength
//               report nothing. alpha is the colour's alpha times
//               fill-opacity (SVG text) and the opacity of the element and its
//               ancestors. underline counts text-decoration on any ancestor up
//               to the root svg. For rotated text every box is the unrotated
//               box, centred where the rotated text is. An HTML label's
//               nested <svg> (an icon) is not text. rows are visual lines:
//               a soft wrap (a long label broken by the browser) starts a new
//               row, and a row's text never begins or ends with whitespace.
//   image       geom: {x, y, w, h} (its own box, which m carries to the root),
//               href, m, png: "data:image/png;base64,..." (the picture drawn
//               at its natural size, longer side at most 2000 px; fitted or
//               cropped to the box's proportions where the element does not
//               simply stretch it) or null when the browser cannot read it. An <img> in an HTML label is
//               an image prim with tag "img", html: true and identity m.
//   other       (tag and bbox only)
//   A foreignObject gives, in order: its HTML boxes, then its <img>s and the
//   shapes of its nested <svg>s in document order, then its text prim. Those
//   nested shapes have the foreignObject's ancestors, then the nested svg and
//   its groups, as anc.
//
// Units: Mermaid's db and the DOM resolved together. An element is a unit
// when its id or data-id (prefix removed) is, exactly,
//   - a db node's domId, or its id when it has no domId:
//     unit { kind: "node" | "subgraph" (isGroup), id: the db node id };
//   - a db edge's id, or that id plus one "_<digits>" suffix (ELK sections):
//     unit { kind: "edge" | "edge_label" (a group: the label), id: the db
//     edge id, start, end }.
// The unit sits on the anc entry of that element, or on the prim when the
// prim's own element is the unit (edge paths). Diagrams without db get none.

import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';

const BRIDGE_VERSION = 4;
const SVG_ID = 'm2d';
const PAGE_TIMEOUT_MS = 60000;
const RANDOM_SEED = 20240101;
const VIEWPORT = { width: 1600, height: 1200, deviceScaleFactor: 1 };
const USAGE = 'usage: node mermaid_bridge.js [--config <config.json>] [--timeout <ms>] [--svg] <in1.mmd> [<in2.mmd> ...]';
// Icon pack package -> the prefixes it is registered under.
const ICON_ALIASES = { 'fa6-solid': ['fa', 'fas'], 'fa6-regular': ['far'], 'fa6-brands': ['fab'] };

// ---- Node driver ------------------------------------------------------------

const fail = (message, exitCode) => Object.assign(new Error(message), { exitCode });

const parseTimeout = (text) => {
  const ms = Number(text);
  if (!Number.isFinite(ms) || ms <= 0) throw fail(`--timeout needs a positive number of milliseconds, not ${text}`, 2);
  return ms;
};

const parseArgs = (args, acc = { config: null, timeout: PAGE_TIMEOUT_MS, svg: false, inputs: [] }) => {
  if (args.length === 0) return acc;
  const [a, ...rest] = args;
  if (a === '--config') {
    if (rest.length === 0) throw fail('--config needs a file name', 2);
    return parseArgs(rest.slice(1), { ...acc, config: rest[0] });
  }
  if (a.startsWith('--config=')) return parseArgs(rest, { ...acc, config: a.slice(9) });
  if (a === '--timeout') {
    if (rest.length === 0) throw fail('--timeout needs a number of milliseconds', 2);
    return parseArgs(rest.slice(1), { ...acc, timeout: parseTimeout(rest[0]) });
  }
  if (a.startsWith('--timeout=')) return parseArgs(rest, { ...acc, timeout: parseTimeout(a.slice(10)) });
  if (a === '--svg') return parseArgs(rest, { ...acc, svg: true });
  if (a.startsWith('--')) throw fail(`unknown option ${a}`, 2);
  return parseArgs(rest, { ...acc, inputs: [...acc.inputs, a] });
};

const readText = (file, what) => {
  try {
    return fs.readFileSync(file, 'utf8').replace(/^﻿/, '');
  } catch (e) {
    throw fail(`cannot read ${what} ${file}: ${e.message}`, 2);
  }
};

const readConfig = (file) => {
  if (file === null) return {};
  const text = readText(file, 'config');
  const parsed = (() => {
    try { return JSON.parse(text); } catch (e) { throw fail(`config ${file} is not JSON: ${e.message}`, 2); }
  })();
  if (parsed === null || typeof parsed !== 'object' || Array.isArray(parsed))
    throw fail(`config ${file} must hold a JSON object`, 2);
  return parsed;
};

// The minified build when it is there, else the plain one.
const preferMin = (dir, base) => {
  const min = path.join(dir, `${base}.min.js`);
  return fs.existsSync(min) ? min : path.join(dir, `${base}.js`);
};

// Installed iconify packs: [{ name, prefixes, file }].
const iconPacksIn = (nm) => {
  const dir = path.join(nm, '@iconify-json');
  const names = fs.existsSync(dir) ? fs.readdirSync(dir).sort() : [];
  return names
    .map((name) => ({ name, prefixes: ICON_ALIASES[name] || [name], file: path.join(dir, name, 'icons.json') }))
    .filter((p) => fs.existsSync(p.file));
};

// An ES module and the relative modules it imports, read from disk:
// { entry, modules: { <file>: { text, deps: { <specifier>: <file> } } } }.
// The page is a file:// page, which may not import another file, so the page
// turns each module into a blob (see pageMain).
const moduleGraph = (entry) => {
  const IMPORT = /(?:from\s*|import\()\s*"(\.[^"]+)"/g;
  const add = (modules, file) => {
    if (modules[file]) return modules;
    const text = fs.readFileSync(file, 'utf8');
    const deps = Object.fromEntries([...text.matchAll(IMPORT)].map((m) => [m[1], path.resolve(path.dirname(file), m[1])]));
    return Object.values(deps).reduce(add, { ...modules, [file]: { text, deps } });
  };
  return { entry, modules: add({}, entry) };
};

const resolveDeps = (dir) => {
  const nm = path.join(dir, 'node_modules');
  const files = {
    html: path.join(nm, '@mermaid-js', 'mermaid-cli', 'dist', 'index.html'),
    mermaid: preferMin(path.join(nm, 'mermaid', 'dist'), 'mermaid'),
    zenuml: preferMin(path.join(nm, '@mermaid-js', 'mermaid-zenuml', 'dist'), 'mermaid-zenuml'),
    mermaidPkg: path.join(nm, 'mermaid', 'package.json'),
  };
  const missing = Object.values(files).filter((f) => !fs.existsSync(f));
  if (missing.length > 0)
    throw fail(`Node dependencies not found under ${nm} (missing ${missing.join(', ')}); ` +
      'set M2D_NODE_DIR to the directory holding node_modules/', 1);
  const puppeteer = (() => {
    try {
      const mod = createRequire(path.join(dir, 'package.json'))('puppeteer');
      return mod.default ?? mod;
    } catch (e) { throw fail(`cannot load puppeteer from ${nm}: ${e.message}`, 1); }
  })();
  const mermaidVersion = JSON.parse(fs.readFileSync(files.mermaidPkg, 'utf8')).version;
  // @mermaid-js/layout-tidy-tree: an ES module, imported into the page when a diagram asks for it.
  const tidyFile = path.join(nm, '@mermaid-js', 'layout-tidy-tree', 'dist', 'mermaid-layout-tidy-tree.core.mjs');
  return { puppeteer, mermaidVersion, files, iconPacks: iconPacksIn(nm), tidy: fs.existsSync(tidyFile) ? moduleGraph(tidyFile) : null };
};

// A pack's icons, read once per run, only when some diagram asks for it.
const iconLoader = (packs) => {
  const cache = new Map();
  return (name) => {
    const pack = packs.find((p) => p.name === name);
    if (!pack) throw new Error(`no icon pack ${name}`);
    if (!cache.has(name)) cache.set(name, JSON.parse(fs.readFileSync(pack.file, 'utf8')));
    return cache.get(name);
  };
};

// Does the diagram text start with "zenuml"? Mermaid's own detection strips
// front matter, %%{...}%% directives and %% comments first.
const FRONT_MATTER = /^-{3}\s*[\n\r](.*?)[\n\r]-{3}\s*[\n\r]+/s;
const isZenuml = (code) =>
  /^\s*zenuml/.test(code.replace(FRONT_MATTER, '').replace(/%%\{[\s\S]*?\}%%/g, '').replace(/\s*%%.*\n/gm, '\n'));

// Resolve with the promise, or with onTimeout() after ms.
const withTimeout = (promise, ms, onTimeout) => {
  const timer = { id: null };
  const timeout = new Promise((resolve) => { timer.id = setTimeout(() => resolve(onTimeout()), ms); });
  return Promise.race([promise, timeout]).finally(() => clearTimeout(timer.id));
};

const mapSeries = (xs, f) =>
  xs.reduce(async (acc, x, i) => [...(await acc), await f(x, i)], Promise.resolve([]));

// kind: 'syntax' (Mermaid refused or failed to draw the diagram), 'timeout',
// or 'bridge' (anything else that went wrong here).
const failure = (message, kind) => ({ ok: false, error: { message, kind } });

// Runs in the page before any script. Mermaid draws some ids from Math.random
// (state dividers, gitGraph commits) and roughjs seeds from it. A seeded
// generator whose state can be reset, also through references captured at
// bundle load, makes output repeatable.
function installSeededRandom(seed) {
  const state = { s: seed >>> 0 };
  Math.random = () => {
    state.s = (state.s + 0x6D2B79F5) >>> 0;
    const t1 = Math.imul(state.s ^ (state.s >>> 15), 1 | state.s);
    const t2 = (t1 + Math.imul(t1 ^ (t1 >>> 7), 61 | t1)) ^ t1;
    return ((t2 ^ (t2 >>> 14)) >>> 0) / 4294967296;
  };
  globalThis.__m2dReseed = () => { state.s = seed >>> 0; };
}

// Runs in the page before any script. Mermaid awaits decode() on a node's
// image and gives up on the whole diagram when it rejects (a dead link, no
// network). Letting decode() settle either way makes Mermaid draw the node
// with an empty picture, which the walker then reports as png: null.
function tolerateBrokenImages() {
  const decode = HTMLImageElement.prototype.decode;
  HTMLImageElement.prototype.decode = function decodeOrCarryOn() {
    return decode.call(this).catch(() => undefined);
  };
}

const renderOnPage = async (page, deps, code, opts) => {
  const zen = isZenuml(code);
  await page.setViewport(VIEWPORT);
  await page.evaluateOnNewDocument(installSeededRandom, RANDOM_SEED);
  await page.evaluateOnNewDocument(tolerateBrokenImages);
  if (deps.iconPacks.length > 0) await page.exposeFunction('__m2dIconPack', opts.loadIcons);
  await page.goto(pathToFileURL(deps.files.html).href);
  await page.addScriptTag({ path: deps.files.mermaid });
  if (zen) await page.addScriptTag({ path: deps.files.zenuml });
  const packs = deps.iconPacks.flatMap((p) => p.prefixes.map((prefix) => [prefix, p.name]));
  // The tidy-tree layout is loaded only for a diagram that names it (front matter or --config).
  const tidy = deps.tidy !== null && (/tidy-tree/.test(code) || /tidy-tree/.test(JSON.stringify(opts.config))) ? deps.tidy : null;
  const res = await page.evaluate(pageMain, { code, config: opts.config, svgId: SVG_ID, zen, packs, tidy, wantSvg: opts.svg });
  if (!res.ok) return res;
  const { ok, type, db, ...rest } = res;
  return { ok, bridge: BRIDGE_VERSION, mermaid: deps.mermaidVersion, type, ...rest, db };
};

const renderOne = async (browser, deps, code, opts, label) => {
  // A page that cannot be opened (the browser died) fails this diagram, not
  // the run: the others still get their own result.
  const page = await browser.newPage().catch((e) => e);
  if (page instanceof Error) return failure(`bridge: cannot open a page: ${page.message}`, 'bridge');
  page.on('console', (msg) => process.stderr.write(`[${label}] ${msg.text()}\n`));
  page.on('pageerror', (err) => process.stderr.write(`[${label}] page error: ${err.message}\n`));
  try {
    return await withTimeout(renderOnPage(page, deps, code, opts), opts.timeout,
      () => failure(`timed out after ${opts.timeout / 1000} s`, 'timeout'));
  } catch (e) {
    return failure(`bridge: ${e.message}`, 'bridge');
  } finally {
    await withTimeout(page.close().catch(() => null), 5000, () => null);
  }
};

const main = async (argv, env) => {
  const args = parseArgs(argv);
  if (args.inputs.length === 0) throw fail(`no input files\n${USAGE}`, 2);
  const config = readConfig(args.config);
  const codes = args.inputs.map((f) => readText(f, 'input'));
  const here = path.dirname(fileURLToPath(import.meta.url));
  const deps = resolveDeps(env.M2D_NODE_DIR || here);
  const opts = { config, timeout: args.timeout, svg: args.svg, loadIcons: iconLoader(deps.iconPacks) };

  const browser = await deps.puppeteer.launch({
    headless: 'shell',
    executablePath: env.PUPPETEER_EXECUTABLE_PATH || undefined,
  }).catch((e) => { throw fail(`cannot start the browser: ${e.message}`, 1); });
  const results = await (async () => {
    try {
      return await mapSeries(codes, (code, i) => renderOne(browser, deps, code, opts, path.basename(args.inputs[i])));
    } finally {
      await browser.close();
    }
  })();
  process.stdout.write(JSON.stringify(results) + '\n');
};

// ---- In-page walker -----------------------------------------------------------
// Runs inside the page (serialised by page.evaluate), so everything it needs
// is defined within it. It knows SVG, CSS and HTML, not diagram types; units
// come from matching Mermaid's db against element ids.

async function pageMain({ code, config, svgId, zen, packs, tidy, wantSvg }) {
  const errMessage = (e) => (e && (e.message || e.str)) || String(e);

  // -- numbers and matrices (m = [a, b, c, d, e, f]) --
  const rnd = (k) => (x) => Math.round(x * k) / k;
  const r3 = rnd(1e3), r4 = rnd(1e4), r6 = rnd(1e6);
  const num = (s, dflt) => { const v = parseFloat(s); return Number.isFinite(v) ? v : dflt; };
  const clamp01 = (x) => Math.max(0, Math.min(1, x));
  const fromDOM = (M) => [M.a, M.b, M.c, M.d, M.e, M.f];
  const IDENTITY = [1, 0, 0, 1, 0, 0];
  const mul = ([a, b, c, d, e, f], [A, B, C, D, E, F]) =>
    [a * A + c * B, b * A + d * B, a * C + c * D, b * C + d * D, a * E + c * F + e, b * E + d * F + f];
  const inv = ([a, b, c, d, e, f]) => {
    const det = a * d - b * c;
    return [d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det];
  };
  const apply = ([a, b, c, d, e, f], [x, y]) => [a * x + c * y + e, b * x + d * y + f];
  const scaleOf = ([a, b, c, d]) => Math.sqrt(Math.abs(a * d - b * c));
  // Mean of the singular values: the mean radius of a unit circle mapped through m.
  const meanRadius = ([a, b, c, d]) => {
    const s = a * a + b * b + c * c + d * d, det = Math.abs(a * d - b * c);
    const root = Math.sqrt(Math.max(0, s * s - 4 * det * det));
    return (Math.sqrt((s + root) / 2) + Math.sqrt(Math.max(0, (s - root) / 2))) / 2;
  };
  const rotOf = ([a, b]) => { const deg = r3(Math.atan2(b, a) * 180 / Math.PI); return deg === -180 ? 180 : deg || 0; };
  const roundM = ([a, b, c, d, e, f]) => [r6(a), r6(b), r6(c), r6(d), r3(e), r3(f)];

  // -- boxes [x, y, w, h] --
  const boxOfPoints = (pts) => {
    const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]);
    const x = Math.min(...xs), y = Math.min(...ys);
    return [x, y, Math.max(...xs) - x, Math.max(...ys) - y];
  };
  const corners = ([x, y, w, h]) => [[x, y], [x + w, y], [x, y + h], [x + w, y + h]];
  const boxThrough = (m, box) => boxOfPoints(corners(box).map((p) => apply(m, p)));
  const unionBoxes = (boxes) => boxOfPoints(boxes.flatMap(corners));
  // Unrotated box: centre mapped through m, sides scaled by m's axis scales.
  const placeBox = (m, [x, y, w, h]) => {
    const [cx, cy] = apply(m, [x + w / 2, y + h / 2]);
    const sx = Math.hypot(m[0], m[1]), sy = Math.hypot(m[2], m[3]);
    return [cx - (w * sx) / 2, cy - (h * sy) / 2, w * sx, h * sy];
  };
  const roundBox = (b) => b.map(r3);
  const rectBox = (r) => [r.left, r.top, r.width, r.height];

  // -- colours and paint --
  const ctx2d = document.createElement('canvas').getContext('2d');
  const canonColour = (s) => {
    ctx2d.fillStyle = '#010203'; ctx2d.fillStyle = s; const a = ctx2d.fillStyle;
    ctx2d.fillStyle = '#040506'; ctx2d.fillStyle = s; const b = ctx2d.fillStyle;
    return a === b ? a : null;
  };
  const hex2 = (v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0');
  const parseColour = (s) => {
    if (!s || s === 'none') return null;
    const c = /^(rgba?\(|#)/.test(s.trim()) ? s.trim() : canonColour(s.trim());
    if (!c) return null;
    const h = /^#([0-9a-f]{6})$/i.exec(c);
    if (h) return { hex: `#${h[1].toUpperCase()}`, a: 1 };
    const m = /^rgba?\(([^)]*)\)$/.exec(c);
    if (!m) return null;
    const parts = m[1].split(/[\s,/]+/).filter(Boolean);
    const chan = (p) => (p.endsWith('%') ? (num(p, 0) * 255) / 100 : num(p, 0));
    const alpha = parts.length > 3 ? (parts[3].endsWith('%') ? num(parts[3], 100) / 100 : num(parts[3], 1)) : 1;
    return { hex: `#${parts.slice(0, 3).map(chan).map(hex2).join('')}`.toUpperCase(), a: alpha };
  };
  const NO_PAINT = { colour: null, a: 0, approx: false, grad: null };
  const urlId = (s) => { const m = /url\(\s*["']?#([^"')]+)["']?\s*\)/.exec(s || ''); return m ? m[1] : null; };
  const hrefOf = (el) => el.getAttribute('href') || el.getAttribute('xlink:href') || '';
  const gradientStop = (el, depth = 0) => {
    if (!el || depth > 4) return null;
    const stop = el.querySelector('stop');
    if (stop) {
      const cs = getComputedStyle(stop);
      const c = parseColour(cs.stopColor);
      return c ? { hex: c.hex, a: c.a * num(cs.stopOpacity, 1) } : null;
    }
    const href = hrefOf(el);
    return href.startsWith('#') ? gradientStop(document.getElementById(href.slice(1)), depth + 1) : null;
  };

  // -- gradients, resolved to root user space --
  const isGradient = (el) => /^(linear|radial)gradient$/i.test(el.tagName);
  // The gradient and the gradients it inherits from through href, nearest first.
  const gradChain = (el, acc = []) => {
    if (!el || !isGradient(el) || acc.includes(el) || acc.length > 8) return acc;
    const href = hrefOf(el);
    return gradChain(href.startsWith('#') ? document.getElementById(href.slice(1)) : null, [...acc, el]);
  };
  const gradAttr = (chain, name, tag) => {
    const g = chain.find((x) => (!tag || x.tagName.toLowerCase() === tag) && x.hasAttribute(name));
    return g ? g.getAttribute(name) : null;
  };
  // A gradient coordinate: a fraction of the box (objectBoundingBox) or user
  // units, a percentage then being of the viewport extent.
  const gradLen = (s, dflt, bbox, extent) => {
    const v = (s === null || !Number.isFinite(parseFloat(s))) ? dflt : s.trim();
    const x = parseFloat(v), pct = /%$/.test(v);
    return bbox ? (pct ? x / 100 : x) : (pct ? (x / 100) * extent : x);
  };
  const viewportOf = (el) => {
    const svg = el.ownerSVGElement || el.closest('svg');
    if (!svg) return [0, 0];
    const vb = svg.viewBox && svg.viewBox.baseVal;
    return vb && vb.width > 0 ? [vb.width, vb.height] : [svg.width.baseVal.value, svg.height.baseVal.value];
  };
  const stopOffset = (s) => {
    const v = (s || '0').trim();
    return clamp01(/%$/.test(v) ? num(v, 0) / 100 : num(v, 0));
  };
  const gradStops = (chain, opacity, br) => {
    const holder = chain.find((g) => [...g.children].some((c) => c.tagName.toLowerCase() === 'stop'));
    if (!holder) return [];
    return [...holder.children].filter((c) => c.tagName.toLowerCase() === 'stop').reduce((acc, stop) => {
      const cs = getComputedStyle(stop);
      const c = parseColour(cs.stopColor) || { hex: '#000000', a: 1 };
      const prev = acc.length > 0 ? acc[acc.length - 1].o : 0;
      const colour = brighten({ colour: c.hex }, br).colour;
      return [...acc, { o: r4(Math.max(prev, stopOffset(stop.getAttribute('offset')))), c: colour, a: r4(c.a * num(cs.stopOpacity, 1) * opacity) }];
    }, []);
  };
  // geo: { el, bb (user-space bbox), m (user space -> root) }.
  const gradientOf = (ref, opacity, br, geo) => {
    const chain = gradChain(ref);
    const stops = gradStops(chain, opacity, br);
    if (!geo || !geo.m || stops.length === 0) return null;
    const bboxUnits = gradAttr(chain, 'gradientUnits') !== 'userSpaceOnUse';
    if (bboxUnits && !(geo.bb && geo.bb[2] > 0 && geo.bb[3] > 0)) return null;
    const tEl = chain.find((g) => g.hasAttribute('gradientTransform'));
    const t = tEl && tEl.gradientTransform.baseVal.consolidate();
    const G = t ? fromDOM(t.matrix) : IDENTITY;
    const B = bboxUnits ? [geo.bb[2], 0, 0, geo.bb[3], geo.bb[0], geo.bb[1]] : IDENTITY;
    const total = mul(geo.m, mul(B, G));
    const [vw, vh] = bboxUnits ? [1, 1] : viewportOf(geo.el);
    const len = (name, tag, dflt, extent) => gradLen(gradAttr(chain, name, tag), dflt, bboxUnits, extent);
    const pt = (p) => apply(total, p).map(r3);
    if (ref.tagName.toLowerCase() === 'lineargradient') {
      const L = (name, dflt, extent) => len(name, 'lineargradient', dflt, extent);
      return { type: 'linear', p1: pt([L('x1', '0%', vw), L('y1', '0%', vh)]), p2: pt([L('x2', '100%', vw), L('y2', '0%', vh)]), stops };
    }
    const R = (name, extent) => len(name, 'radialgradient', '50%', extent);
    const diag = Math.sqrt((vw * vw + vh * vh) / 2);
    return { type: 'radial', c: pt([R('cx', vw), R('cy', vh)]), r: r3(R('r', diag) * meanRadius(total)), stops };
  };

  // Paint from a computed fill/stroke value; opacity = property opacity x
  // effective opacity; br = brightness factor; geo for gradients.
  const paintOf = (value, opacity, br = 1, geo = null) => {
    const id = urlId(value);
    if (id) {
      const ref = document.getElementById(id);
      if (!ref) return paintOf(value.replace(/^\s*url\([^)]*\)\s*/, '') || 'none', opacity, br, geo);
      const stop = /gradient$/i.test(ref.tagName) ? gradientStop(ref) : null;
      const c = stop || { hex: '#808080', a: 1 };
      const grad = isGradient(ref) ? gradientOf(ref, opacity, br, geo) : null;
      const visible = grad ? grad.stops.some((s) => s.a > 0) : c.a * opacity > 0;
      return visible ? { ...brighten({ colour: c.hex }, br), a: r4(c.a * opacity), approx: true, grad } : NO_PAINT;
    }
    const c = parseColour(value);
    return c && c.a * opacity > 0 ? { ...brighten({ colour: c.hex }, br), a: r4(c.a * opacity), approx: false, grad: null } : NO_PAINT;
  };
  // Marker content may paint with context-fill / context-stroke.
  const CONTEXT_PAINT = { colour: 'context', a: 1, approx: false, grad: null };
  const BRIGHT = /^brightness\(\s*(-?[\d.]+)(%?)\s*\)$/;
  const brightnessOf = (cs) => {
    const m = BRIGHT.exec((cs.filter || '').trim());
    return m ? num(m[1], 1) / (m[2] ? 100 : 1) : 1;
  };
  function brighten(paint, k) {
    if (k === 1 || !/^#[0-9A-F]{6}$/.test(paint.colour || '')) return paint;
    const c = [1, 3, 5].map((i) => parseInt(paint.colour.slice(i, i + 2), 16) * k);
    return { ...paint, colour: `#${c.map(hex2).join('')}`.toUpperCase() };
  }
  const parseDash = (s, scale) => {
    if (!s || s === 'none') return null;
    const v = s.split(/[\s,]+/).filter(Boolean).map((p) => parseFloat(p));
    // "1, 0" (Mermaid's markers) has no gaps: a solid line.
    const gapless = v.length % 2 === 0 && v.every((x, k) => k % 2 === 0 || x === 0);
    return v.length === 0 || v.some((x) => !Number.isFinite(x) || x < 0) || v.every((x) => x === 0) || gapless
      ? null : v.map((x) => r3(x * scale));
  };

  const capOf = (s) => (s === 'round' || s === 'square' ? s : 'butt');
  const joinOf = (s) => (s === 'round' || s === 'bevel' ? s : 'miter');
  const limitOf = (s) => { const v = parseFloat(s); return Number.isFinite(v) && v >= 1 ? r3(v) : 4; };

  // -- fonts --
  const GENERIC = {
    'sans-serif': 'Arial', serif: 'Times New Roman', monospace: 'Courier New', cursive: 'Comic Sans MS',
    fantasy: 'Impact', 'system-ui': 'Segoe UI', 'ui-sans-serif': 'Arial', 'ui-serif': 'Times New Roman',
    'ui-monospace': 'Courier New', 'ui-rounded': 'Arial', math: 'Cambria Math', emoji: 'Segoe UI Emoji',
  };
  const splitFamilies = (s) =>
    (s.match(/"[^"]*"|'[^']*'|[^,]+/g) || []).map((f) => f.trim().replace(/^["']|["']$/g, '').trim()).filter(Boolean);
  const PROBE = 'mmmmmmmmmmlli1WQ@#';
  const widthIn = (font) => { ctx2d.font = font; return ctx2d.measureText(PROBE).width; };
  const isInstalled = (name) =>
    ['monospace', 'serif', 'sans-serif'].some((g) => widthIn(`72px "${name}", ${g}`) !== widthIn(`72px ${g}`));
  const fontCache = new Map();
  const concreteFont = (family) => {
    if (!fontCache.has(family)) {
      const pick = splitFamilies(family).map((f) => GENERIC[f.toLowerCase()] || (isInstalled(f) ? f : null)).find(Boolean);
      fontCache.set(family, pick || 'Arial');
    }
    return fontCache.get(family);
  };

  // -- element facts --
  const stripId = (id) => (id || '').replace(new RegExp(`^${svgId}[_-]`), '');
  // Long values (Mermaid's base64 `data-points` on edges) identify nothing
  // and would dominate the output, so they are left out.
  const dataOf = (el) => Object.fromEntries([...el.attributes]
    .filter((a) => a.name.startsWith('data-') && a.value.length <= 120)
    .map((a) => [a.name.slice(5), a.value]));
  const clsOf = (el) => el.getAttribute('class') || '';
  const CONTAINERS = new Set(['g', 'a', 'svg', 'switch']);
  const withUnit = (el, ctx) => { const u = ctx.unitOf(el); return u ? { unit: u } : {}; };
  const ancEntry = (el, ctx) => {
    const id = stripId(el.getAttribute('id')), cls = clsOf(el), data = dataOf(el);
    const href = el.tagName.toLowerCase() === 'a' ? hrefOf(el) : '';
    const hasData = Object.keys(data).length > 0;
    return { n: ctx.serial.get(el), id, cls, ...(hasData ? { data } : {}), ...(href ? { href } : {}), ...withUnit(el, ctx) };
  };
  const head = (kind, tag, el, ctx, bbox) =>
    ({ kind, tag, n: ctx.serial.get(el), id: stripId(el.getAttribute ? el.getAttribute('id') : el.id), cls: clsOf(el), data: dataOf(el), anc: ctx.anc, bbox: roundBox(bbox), ...withUnit(el, ctx) });
  const safeBBox = (el) => { try { const b = el.getBBox(); return [b.x, b.y, b.width, b.height]; } catch (e) { return null; } };

  // -- units: db nodes and edges matched to elements by id / data-id --
  const unitIndex = (db) => {
    if (!db) return () => null;
    const str = (x) => (x === null || x === undefined ? '' : String(x));
    const nodeUnit = (n) => ({ kind: n.isGroup ? 'subgraph' : 'node', id: str(n.id) });
    // An element is a node's when its id is the node's domId or the node's
    // id: a composite state has a domId, yet its element carries the id. The
    // domId entries come last so that they win where the two collide.
    const nodes = new Map([
      ...db.nodes.filter((n) => str(n.id)).map((n) => [str(n.id), nodeUnit(n)]),
      ...db.nodes.filter((n) => str(n.domId)).map((n) => [str(n.domId), nodeUnit(n)]),
    ]);
    const edges = new Map(db.edges.filter((e) => str(e.id))
      .map((e) => [str(e.id), { id: str(e.id), ...('start' in e ? { start: e.start } : {}), ...('end' in e ? { end: e.end } : {}) }]));
    const edgeFor = (k) => edges.get(k) || (/_\d+$/.test(k) ? edges.get(k.replace(/_\d+$/, '')) : undefined);
    // A node and an edge may share an id (a state called "edge0"). A drawn
    // element such as a path is an edge's before it is a node's; a container
    // is a node's by its own id before it is an edge's label by its data-id.
    return (el) => {
      if (!el.getAttribute) return null;
      const id = stripId(el.getAttribute('id'));
      const keys = [id, stripId(el.getAttribute('data-id'))].filter(Boolean);
      const container = CONTAINERS.has(el.tagName.toLowerCase());
      const nodeBy = (ks) => ks.map((k) => nodes.get(k)).find(Boolean) || null;
      const edgeBy = (ks) => {
        const edge = ks.map(edgeFor).find(Boolean);
        return edge ? { kind: container ? 'edge_label' : 'edge', ...edge } : null;
      };
      return container
        ? nodeBy([id].filter(Boolean)) || edgeBy(keys) || nodeBy(keys)
        : edgeBy(keys) || nodeBy(keys);
    };
  };

  // -- the root --
  const container = document.getElementById('container');
  const rootInvOf = (root) => inv(fromDOM(root.getScreenCTM()));
  const matrixOf = (rootInv, el) => { const M = el.getScreenCTM(); return M ? mul(rootInv, fromDOM(M)) : null; };

  // -- shapes --
  const GEOM = {
    rect: (el, cs, bb) => {
      if (!(bb[2] > 0 && bb[3] > 0)) return null;
      const rx0 = num(cs.rx, NaN), ry0 = num(cs.ry, NaN);
      const rx = Number.isFinite(rx0) ? rx0 : Number.isFinite(ry0) ? ry0 : 0;
      const ry = Number.isFinite(ry0) ? ry0 : rx;
      return { x: r3(bb[0]), y: r3(bb[1]), w: r3(bb[2]), h: r3(bb[3]), rx: r3(Math.min(rx, bb[2] / 2)), ry: r3(Math.min(ry, bb[3] / 2)) };
    },
    ellipse: (el, cs, bb) => (bb[2] > 0 && bb[3] > 0
      ? { cx: r3(bb[0] + bb[2] / 2), cy: r3(bb[1] + bb[3] / 2), rx: r3(bb[2] / 2), ry: r3(bb[3] / 2) } : null),
    line: (el) => ({ x1: r3(el.x1.baseVal.value), y1: r3(el.y1.baseVal.value), x2: r3(el.x2.baseVal.value), y2: r3(el.y2.baseVal.value) }),
    poly: (el) => {
      const points = [...el.points].map((p) => [r3(p.x), r3(p.y)]);
      return points.length >= 2 ? { points, closed: el.tagName.toLowerCase() === 'polygon' } : null;
    },
    path: (el) => { const d = (el.getAttribute('d') || '').trim(); return d ? { d } : null; },
  };
  const SHAPE_KIND = { rect: 'rect', circle: 'ellipse', ellipse: 'ellipse', line: 'line', polygon: 'poly', polyline: 'poly', path: 'path' };
  const MARKABLE = new Set(['line', 'poly', 'path']);
  const gradField = (name, paint) => (paint.grad ? { [name]: paint.grad } : {});

  const shapePrim = (el, tag, cs, ctx) => {
    const kind = SHAPE_KIND[tag];
    const bb = safeBBox(el);
    const m = ctx.mOf(el);
    if (!bb || !m) return [];
    const geom = GEOM[kind](el, cs, bb);
    if (!geom) return [];
    const scale = scaleOf(m);
    const geo = { el, bb, m };
    const shapePaint = (v, o) => {
      if (/^context-(fill|stroke)$/.test(v) && ctx.inMarker) return CONTEXT_PAINT;
      return paintOf(/currentcolor/i.test(v) ? cs.color : v, o, ctx.br, geo);
    };
    const fill = kind === 'line' ? NO_PAINT : shapePaint(cs.fill, num(cs.fillOpacity, 1) * ctx.op);
    const width = num(cs.strokeWidth, 0);
    const stroke = width > 0 ? shapePaint(cs.stroke, num(cs.strokeOpacity, 1) * ctx.op) : NO_PAINT;
    if (fill.colour === null && stroke.colour === null) return [];
    const marker = (v) => (MARKABLE.has(kind) && v && v !== 'none' ? stripId(urlId(v)) : null);
    return [{
      ...head(kind, tag, el, ctx, boxThrough(m, bb)),
      m: roundM(m), geom,
      fill: fill.colour, fill_a: fill.a, fill_approx: fill.approx, ...gradField('fill_grad', fill),
      ...(fill.colour ? { fill_rule: cs.fillRule === 'evenodd' ? 'evenodd' : 'nonzero' } : {}),
      stroke: stroke.colour, stroke_a: stroke.a, stroke_approx: stroke.approx, ...gradField('stroke_grad', stroke),
      stroke_w: stroke.colour ? r3(width * scale) : 0,
      dash: stroke.colour ? parseDash(cs.strokeDasharray, scale) : null,
      cap: stroke.colour ? capOf(cs.strokeLinecap) : 'butt',
      join: stroke.colour ? joinOf(cs.strokeLinejoin) : 'miter',
      miter_limit: stroke.colour ? limitOf(cs.strokeMiterlimit) : 4,
      marker_start: marker(cs.markerStart), marker_end: marker(cs.markerEnd),
      ...(ctx.inline ? { inline: true } : {}),
    }];
  };

  // -- text --
  // With `whole` set, a <math> element is one item (a formula), not its text nodes.
  const isMath = (n) => n.nodeType === Node.ELEMENT_NODE && n.localName === 'math';
  const textNodesIn = (el, skipTags, whole = false) => [...el.childNodes].flatMap((n) => {
    if (n.nodeType === Node.TEXT_NODE) return [n];
    if (whole && isMath(n)) return [n];
    return n.nodeType === Node.ELEMENT_NODE && !skipTags.has(n.tagName.toLowerCase()) ? textNodesIn(n, skipTags, whole) : [];
  });
  // The text of an item of textNodesIn: a text node's data, a formula's text.
  const itemText = (n) => (n.nodeType === Node.TEXT_NODE ? n.data : n.textContent);
  const SVG_TEXT_SKIP = new Set(['title', 'desc']);
  const HTML_TEXT_SKIP = new Set(['svg']); // an icon in a label is not text
  // text-decoration does not inherit and is not carried into a foreignObject,
  // but Mermaid puts it on the group around one (static class members): look
  // up to the root svg.
  const isUnderlined = (el, root) =>
    !!el && (getComputedStyle(el).textDecorationLine.includes('underline') || (el !== root && isUnderlined(el.parentElement, root)));
  const htmlOpacity = (el, stop) => (el === stop || !el ? 1 : num(getComputedStyle(el).opacity, 1) * htmlOpacity(el.parentElement, stop));
  // tc: { html, scale, op (opacity above the text element), stop (the text
  // element), root }
  const styleOf = (el, tc) => {
    const cs = getComputedStyle(el);
    const colour = (tc.html ? parseColour(cs.color) : parseColour(cs.fill) || parseColour(cs.color)) || { hex: '#000000', a: 1 };
    const own = tc.html ? htmlOpacity(el, tc.stop) : num(cs.fillOpacity, 1);
    return {
      bold: num(cs.fontWeight, 400) >= 600 || cs.fontWeight === 'bold',
      italic: /italic|oblique/.test(cs.fontStyle),
      underline: isUnderlined(el, tc.root),
      color: colour.hex,
      alpha: r4(clamp01(colour.a * own * tc.op)),
      size: r3(num(cs.fontSize, 16) * tc.scale),
      family: cs.fontFamily,
      font: concreteFont(cs.fontFamily),
    };
  };
  const sameStyle = (a, b) => ['bold', 'italic', 'underline', 'color', 'alpha', 'size', 'family', 'font'].every((k) => a[k] === b[k]);
  const PRESERVE = /^(pre|pre-wrap|break-spaces)$/;

  // The advance (local px) of a space in the font a computed style names,
  // measured once per font.
  const spaceAdvances = new Map();
  const measureContext = document.createElement('canvas').getContext('2d');
  const spaceAdvance = (cs) => {
    const font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
    if (!spaceAdvances.has(font)) {
      measureContext.font = font;
      spaceAdvances.set(font, measureContext.measureText(' ').width);
    }
    return spaceAdvances.get(font);
  };

  // Words of a text container: { t, style, box (in the container's local frame), space, ltr, advance (of a space) }.
  const wordsOf = (el, tc, toLocal) => {
    const nodes = textNodesIn(el, tc.html ? HTML_TEXT_SKIP : SVG_TEXT_SKIP, tc.html);
    const offsets = nodes.reduce((acc, n) => [...acc, acc[acc.length - 1] + itemText(n).length], [0]);
    const full = nodes.map(itemText).join('');
    const localBox = (rects) => unionBoxes(rects.map((r) => boxThrough(toLocal, rectBox(r))));
    // The drawn rects of node.data[from, to).
    const rectsOf = (node, from, to) => {
      const range = document.createRange();
      range.setStart(node, from);
      range.setEnd(node, to);
      return [...range.getClientRects()].filter((r) => r.width > 0 || r.height > 0);
    };
    return nodes.flatMap((node, k) => {
      // A formula is one word: its text, its drawn box, the MathML itself.
      if (isMath(node)) {
        const cs = getComputedStyle(node);
        const r = node.getBoundingClientRect();
        if (cs.display === 'none' || cs.visibility !== 'visible' || !(r.width > 0 && r.height > 0)) return [];
        return [{
          t: node.textContent, style: styleOf(node, tc), box: localBox([r]), ltr: cs.direction === 'ltr', src: node,
          space: offsets[k] > 0 && /\s/.test(full[offsets[k] - 1]), math: new XMLSerializer().serializeToString(node),
        }];
      }
      const parent = node.parentElement;
      const pcs = getComputedStyle(parent);
      if (pcs.display === 'none' || pcs.visibility !== 'visible') return [];
      const style = styleOf(parent, tc);
      const ltr = pcs.direction === 'ltr';
      // At g (an index into node.data) is the word's text; whitespace before it in the source?
      const advance = spaceAdvance(pcs);
      const word = (t, box, g) => ({ t, style, box, ltr, src: parent, advance, space: offsets[k] + g > 0 && /\s/.test(full[offsets[k] + g - 1]) });
      if (!PRESERVE.test(pcs.whiteSpace)) {
        return [...node.data.matchAll(/\S+/g)].flatMap((mt) => {
          const rects = rectsOf(node, mt.index, mt.index + mt[0].length);
          return rects.length === 0 ? [] : [word(mt[0], localBox(rects), mt.index)];
        });
      }
      // Preserved whitespace: a text node can hold several visual lines (a soft wrap
      // is not a character, so no match boundary marks it). Walk the non-space
      // tokens and start a new piece when one's centre is below the piece's box;
      // a piece keeps the whitespace between its tokens as written but not at its
      // ends (trailing spaces hang at a line's end). A token broken across lines
      // by overflow-wrap is left whole.
      return [...node.data.matchAll(/[^\n]+/g)].flatMap((mt) => {
        const tokens = [...mt[0].matchAll(/\S+/g)].flatMap((tk) => {
          const rects = rectsOf(node, mt.index + tk.index, mt.index + tk.index + tk[0].length);
          return rects.length === 0 ? [] : [{ from: mt.index + tk.index, to: mt.index + tk.index + tk[0].length, box: localBox(rects) }];
        });
        const pieces = tokens.reduce((acc, tk) => {
          const last = acc[acc.length - 1];
          const cy = tk.box[1] + tk.box[3] / 2;
          return last && cy >= last.box[1] && cy <= last.box[1] + last.box[3]
            ? [...acc.slice(0, -1), { from: last.from, to: tk.to, box: unionBoxes([last.box, tk.box]) }]
            : [...acc, tk];
        }, []);
        return pieces.map((pc) => word(node.data.slice(pc.from, pc.to), pc.box, pc.from));
      });
    });
  };
  // Group words into rows: a word joins the row its vertical centre falls in (any
  // row, not just the last), else starts a new one. Rows come out top to bottom.
  // Within a row, words are in DOM order, except that a row of left-to-right words
  // only is put in x order (inline boxes from different text nodes can be reordered
  // by floats or inline-blocks); text whose direction is not ltr keeps DOM order,
  // since a sort by x would reverse it wrongly.
  const groupRows = (words) => words.reduce((rows, w) => {
    const cy = w.box[1] + w.box[3] / 2;
    const at = rows.findIndex((r) => cy >= r.box[1] && cy <= r.box[1] + r.box[3]);
    return at >= 0
      ? rows.map((r, i) => (i === at ? { box: unionBoxes([r.box, w.box]), words: [...r.words, w] } : r))
      : [...rows, { box: w.box, words: [w] }];
  }, []).sort((a, b) => a.box[1] - b.box[1])
    .map((r) => (r.words.every((w) => w.ltr) ? { ...r, words: [...r.words].sort((a, b) => a.box[0] - b.box[0]) } : r));
  // A space separates words with source whitespace between them, or a visible gap.
  const needsSpace = (prev, w) => w.space || w.box[0] - (prev.box[0] + prev.box[2]) > 0.25 * w.style.size;
  // How far (root px) the gap between two neighbouring words exceeds a space
  // by, when it exceeds it by more than 1 px (an icon sits in it); else 0.
  const GAP_MIN = 1;
  const extraGap = (prev, w, scale) => {
    if (!prev || prev.math !== undefined || w.math !== undefined || !prev.ltr || !w.ltr) return 0;
    const extra = w.box[0] - (prev.box[0] + prev.box[2]) - Math.max(prev.advance, w.advance);
    return extra > GAP_MIN ? r3(extra * scale) : 0;
  };
  const mergeRuns = (words, scale) => words.reduce((runs, w, k) => {
    const last = runs[runs.length - 1];
    const gap = k > 0 ? extraGap(words[k - 1], w, scale) : 0;
    const sep = k > 0 && !gap && needsSpace(words[k - 1], w) ? ' ' : '';
    // A wide gap is a run of one space of its own, between runs of their own.
    if (gap) return [...runs, { t: ' ', ...words[k - 1].style, spacing: gap }, { t: w.t, ...w.style, ...(w.math !== undefined ? { math: w.math } : {}) }];
    // A formula is a run of its own; the space after one goes with the next text.
    if (w.math !== undefined) {
      const before = last && sep && last.math === undefined ? [...runs.slice(0, -1), { ...last, t: last.t + sep }] : runs;
      return [...before, { t: w.t, ...w.style, math: w.math }];
    }
    if (last && last.math !== undefined) return [...runs, { t: sep + w.t, ...w.style }];
    if (last && sameStyle(last, w.style)) return [...runs.slice(0, -1), { ...last, t: last.t + sep + w.t }];
    const before = last && sep ? [...runs.slice(0, -1), { ...last, t: last.t + sep }] : runs;
    return [...before, { t: w.t, ...w.style }];
  }, []);
  // SVG textLength with spacing adjustment (the default) makes the browser
  // change every gap between characters so that the text is exactly that
  // long (Mermaid's C4 stereotypes). The change per gap, px: (drawn length -
  // natural length) / (characters - 1), the natural length measured with the
  // attribute off. null when the row's text has no such attribute.
  const squeezeOf = (words, tc) => {
    const holderOf = (e) => (!e || !e.hasAttribute ? null
      : e.hasAttribute('textLength') ? e : e === tc.stop ? null : holderOf(e.parentElement));
    const holder = tc.html || words.length === 0 ? null : holderOf(words[0].src);
    if (!holder || holder.getAttribute('lengthAdjust') === 'spacingAndGlyphs') return null;
    const chars = holder.getNumberOfChars();
    if (!(chars > 1)) return null;
    const drawn = holder.textLength.baseVal.value;
    const attr = holder.getAttribute('textLength');
    holder.removeAttribute('textLength');
    const natural = holder.getComputedTextLength();
    holder.setAttribute('textLength', attr);
    return r4(((drawn - natural) / (chars - 1)) * tc.scale);
  };
  const ALIGN = { left: 'start', start: 'start', center: 'middle', right: 'end', end: 'end', justify: 'start', '-webkit-center': 'middle' };
  const blockOf = (el, stop) =>
    (el === stop || !el.parentElement || !/^inline/.test(getComputedStyle(el).display) ? el : blockOf(el.parentElement, stop));
  const htmlAnchor = (fo) => {
    const first = textNodesIn(fo, HTML_TEXT_SKIP).find((n) => /\S/.test(n.data));
    const block = first ? blockOf(first.parentElement, fo) : fo;
    return ALIGN[getComputedStyle(block).textAlign] || 'start';
  };
  const foLocalBox = (fo) => [fo.x.baseVal.value, fo.y.baseVal.value, fo.width.baseVal.value, fo.height.baseVal.value];
  const textPrim = (el, tag, ctx, html, frame) => {
    // client space -> root (rootInv) -> the element's own user space (inverse frame)
    const tc = { html, scale: scaleOf(frame), op: ctx.op, stop: el, root: ctx.root };
    const words = wordsOf(el, tc, mul(inv(frame), ctx.rootInv));
    if (words.length === 0) return [];
    // Client rects are axis-aligned, so mapping them back into the element's
    // frame recovers word boxes exactly only at multiples of 90 degrees. At
    // other angles: one row, boxed by the element's own local box.
    const rot = rotOf(frame);
    const local = rot % 90 === 0 ? groupRows(words)
      : [{ box: (html ? foLocalBox(el) : safeBBox(el)) || unionBoxes(words.map((w) => w.box)), words }];
    const anchor = getComputedStyle(el).textAnchor;
    return [{
      ...head('text', tag, el, ctx, placeBox(frame, unionBoxes(local.map((r) => r.box)))),
      html,
      anchor: html ? htmlAnchor(el) : (['start', 'middle', 'end'].includes(anchor) ? anchor : 'start'),
      rot,
      rows: local.map((r) => {
        const spacing = squeezeOf(r.words, tc);
        return { bbox: roundBox(placeBox(frame, r.box)), runs: mergeRuns(r.words, tc.scale), ...(spacing === null ? {} : { spacing }) };
      }),
    }];
  };

  // -- foreignObject: background boxes, images and icons, then the text --
  const htmlRect = (el, fo, ctx, scale) => {
    const cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility !== 'visible') return [];
    const op = ctx.op * htmlOpacity(el, fo);
    const fill = paintOf(cs.backgroundColor, op, ctx.br);
    if (fill.colour === null) return [];
    // An inline element paints only on its own line fragments: one box per
    // client rect with a size, leaving out the rect of a block it holds (the
    // browser lists that block among its client rects, but the span does not
    // paint it); none for a span holding only a block.
    const near = (a, b) => ['x', 'y', 'width', 'height'].every((k) => Math.abs(a[k] - b[k]) < 0.5);
    const blockKids = [...el.children].filter((k) => !/^(inline|contents|none)/.test(getComputedStyle(k).display))
      .map((k) => k.getBoundingClientRect());
    const rects = cs.display === 'inline'
      ? [...el.getClientRects()].filter((r) => !blockKids.some((b) => near(r, b)))
      : [el.getBoundingClientRect()];
    const bw = num(cs.borderTopWidth, 0);
    const border = bw > 0 && cs.borderTopStyle !== 'none' && cs.borderTopStyle !== 'hidden' ? paintOf(cs.borderTopColor, op, ctx.br) : NO_PAINT;
    const rad = r3(num(cs.borderTopLeftRadius, 0) * scale);
    return rects.filter((r) => r.width > 0 && r.height > 0).map((r) => {
      const box = boxThrough(ctx.rootInv, rectBox(r));
      return {
        ...head('rect', el.tagName.toLowerCase(), el, ctx, box),
        m: IDENTITY,
        geom: { x: r3(box[0]), y: r3(box[1]), w: r3(box[2]), h: r3(box[3]), rx: rad, ry: rad },
        fill: fill.colour, fill_a: fill.a, fill_approx: false,
        stroke: border.colour, stroke_a: border.a, stroke_approx: false, stroke_w: border.colour ? r3(bw * scale) : 0,
        cap: 'butt', join: 'miter', miter_limit: 4,
        dash: null, marker_start: null, marker_end: null,
        html: true,
      };
    });
  };
  // An image's own box, in the space its matrix starts from, as a rect's is.
  const boxGeom = (b) => ({ x: r3(b[0]), y: r3(b[1]), w: r3(b[2]), h: r3(b[3]) });
  const htmlImagePrim = (img, fo, ctx) => {
    const cs = getComputedStyle(img);
    if (cs.display === 'none' || cs.visibility !== 'visible' || ctx.op * htmlOpacity(img, fo) <= 0) return [];
    const r = img.getBoundingClientRect();
    if (!(r.width > 0 && r.height > 0)) return [];
    const box = boxThrough(ctx.rootInv, rectBox(r));
    return [{ ...head('image', 'img', img, ctx, box), geom: boxGeom(box), href: cutData(img.getAttribute('src') || ''), m: IDENTITY, png: ctx.pngs.get(img) ?? null, html: true }];
  };
  // Is el inside an <svg> nested in the foreignObject's HTML?
  const inNestedSvg = (el, fo) => !!el.parentElement && el.parentElement !== fo &&
    (el.parentElement.tagName.toLowerCase() === 'svg' || inNestedSvg(el.parentElement, fo));
  const nestedSvgPrims = (svg, fo, ctx) => {
    const r = svg.getBoundingClientRect();
    if (!(r.width > 0 && r.height > 0)) return [];
    return walk(svg, { ...ctx, op: ctx.op * htmlOpacity(svg.parentElement, fo), inline: true });
  };
  const foreignPrims = (fo, ctx) => {
    const frame = matrixOf(ctx.rootInv, fo);
    if (!frame) return [];
    const all = [...fo.querySelectorAll('*')];
    const boxes = all.flatMap((el) => htmlRect(el, fo, ctx, scaleOf(frame)));
    const content = all.filter((el) => /^(img|svg)$/.test(el.tagName.toLowerCase()) && !inNestedSvg(el, fo))
      .flatMap((el) => (el.tagName.toLowerCase() === 'img' ? htmlImagePrim(el, fo, ctx) : nestedSvgPrims(el, fo, ctx)));
    return [...boxes, ...content, ...textPrim(fo, 'foreignobject', ctx, true, frame)];
  };

  const imagePrim = (el, ctx) => {
    const bb = safeBBox(el), m = matrixOf(ctx.rootInv, el);
    if (!bb || !m || !(bb[2] > 0 && bb[3] > 0)) return [];
    return [{ ...head('image', 'image', el, ctx, boxThrough(m, bb)), geom: boxGeom(bb), href: cutData(hrefOf(el)), m: roundM(m), png: ctx.pngs.get(el) ?? null }];
  };
  const otherPrim = (el, tag, ctx) => {
    if (!(el instanceof SVGGraphicsElement)) return [];
    const bb = safeBBox(el), m = matrixOf(ctx.rootInv, el);
    if (!bb || !m || !(bb[2] > 0 || bb[3] > 0)) return [];
    return [head('other', tag, el, ctx, boxThrough(m, bb))];
  };

  // -- pictures: each <image> and <img> drawn onto a canvas at natural size --
  const MAX_PICTURE = 2000;
  const pictureTimeout = (ms) => new Promise((resolve, reject) => setTimeout(() => reject(new Error('timeout')), ms));
  const loaded = (im) => new Promise((resolve, reject) => { im.onload = resolve; im.onerror = () => reject(new Error('unreadable')); });
  // How an element shows its picture in its box: stretched to it ('fill'),
  // fitted inside it ('meet') or cropped to cover it ('slice'), and where the
  // picture sits along each axis when the proportions differ (0, 0.5 or 1).
  const SVG_ALIGN = { 2: [0, 0], 3: [0.5, 0], 4: [1, 0], 5: [0, 0.5], 6: [0.5, 0.5], 7: [1, 0.5], 8: [0, 1], 9: [0.5, 1], 10: [1, 1] };
  const CSS_FIT = { contain: 'meet', 'scale-down': 'meet', cover: 'slice' };
  const share = (text) => { const v = parseFloat(text); return Number.isFinite(v) && /%$/.test(text) ? v / 100 : 0.5; };
  const fitOf = (el) => {
    if (el.tagName.toLowerCase() === 'img') {
      const cs = getComputedStyle(el), at = cs.objectPosition.split(/\s+/);
      return { box: [el.clientWidth, el.clientHeight], mode: CSS_FIT[cs.objectFit] || 'fill', at: [share(at[0] || ''), share(at[1] || '')] };
    }
    const par = el.preserveAspectRatio && el.preserveAspectRatio.baseVal, bb = safeBBox(el) || [0, 0, 0, 0];
    const at = par ? SVG_ALIGN[par.align] : null;
    return { box: [bb[2], bb[3]], mode: !at ? 'fill' : par.meetOrSlice === 2 ? 'slice' : 'meet', at: at || [0.5, 0.5] };
  };
  // The part of a w x h picture a box of the given proportions shows, as a
  // canvas size and where the picture is drawn on it. Word stretches a picture
  // to its box, so anything but a plain stretch is settled here.
  const frameOf = (w, h, fit) => {
    const boxAspect = fit.box[0] / fit.box[1], wide = w / h > boxAspect;
    if (fit.mode === 'fill' || !(boxAspect > 0) || Math.abs(w / h / boxAspect - 1) < 0.01) return { cw: w, ch: h, x: 0, y: 0 };
    const cover = fit.mode === 'slice';
    const cw = wide === cover ? h * boxAspect : w, ch = wide === cover ? h : w / boxAspect;
    return { cw, ch, x: (cw - w) * fit.at[0], y: (ch - h) * fit.at[1] };
  };
  const pngOf = async (url, fit) => {
    try {
      if (!url) return null;
      const im = new Image();
      if (!/^data:/i.test(url)) im.crossOrigin = 'anonymous';
      const ready = loaded(im);
      im.src = url;
      await Promise.race([ready, pictureTimeout(10000)]);
      const w = im.naturalWidth || fit.box[0], h = im.naturalHeight || fit.box[1];
      if (!(w > 0 && h > 0)) return null;
      const f = frameOf(w, h, fit);
      // Never above the size cap; a framed picture of a few pixels is drawn
      // larger so that rounding does not change its proportions.
      const framed = f.cw !== w || f.ch !== h;
      const k = Math.min(MAX_PICTURE / Math.max(f.cw, f.ch), framed ? Math.max(1, 16 / Math.min(f.cw, f.ch)) : 1);
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.round(f.cw * k));
      canvas.height = Math.max(1, Math.round(f.ch * k));
      canvas.getContext('2d').drawImage(im, f.x * k, f.y * k, w * k, h * k);
      return canvas.toDataURL('image/png');
    } catch (e) {
      return null;
    }
  };
  const picturesIn = async (root) => {
    const els = [...root.querySelectorAll('image, img')];
    const url = (el) => (el.tagName.toLowerCase() === 'img' ? el.getAttribute('src') : hrefOf(el));
    const pngs = await Promise.all(els.map((el) => pngOf(url(el), fitOf(el))));
    return new Map(els.map((el, k) => [el, pngs[k]]));
  };

  // -- the walk --
  const SKIP = new Set(['defs', 'marker', 'clippath', 'mask', 'symbol', 'pattern', 'style', 'title', 'desc',
    'metadata', 'script', 'lineargradient', 'radialgradient', 'filter']);
  const emit = (el, tag, cs, ctx) => {
    if (SHAPE_KIND[tag]) return shapePrim(el, tag, cs, ctx);
    if (tag === 'text') { const f = matrixOf(ctx.rootInv, el); return f ? textPrim(el, 'text', ctx, false, f) : []; }
    if (tag === 'foreignobject') return foreignPrims(el, ctx);
    if (tag === 'image') return imagePrim(el, ctx);
    return otherPrim(el, tag, ctx);
  };
  // Below the root, an <svg> is nested: an icon, so its shapes are inline.
  function walk(el, ctx) {
    const tag = el.tagName.toLowerCase();
    if (SKIP.has(tag)) return [];
    const cs = getComputedStyle(el);
    if (cs.display === 'none') return [];
    const op = ctx.op * num(cs.opacity, 1);
    if (op <= 0) return [];
    const br = ctx.br * brightnessOf(cs);
    if (CONTAINERS.has(tag)) {
      const inner = { ...ctx, op, br, anc: [...ctx.anc, ancEntry(el, ctx)], inline: ctx.inline || tag === 'svg' };
      return [...el.children].flatMap((ch) => walk(ch, inner));
    }
    return cs.visibility === 'visible' ? emit(el, tag, cs, { ...ctx, op, br }) : [];
  }

  // -- marker definitions --
  const MARKER_SHAPES = new Set(['rect', 'ellipse', 'line', 'poly', 'path']);
  const ownMatrix = (el) => {
    const t = el.transform && el.transform.baseVal && el.transform.baseVal.consolidate();
    return t ? fromDOM(t.matrix) : IDENTITY;
  };
  // Matrix of an element in marker content coordinates: only transforms below the <marker>.
  const markerMatrixOf = (marker) => {
    const f = (el) => (el === marker ? IDENTITY : mul(f(el.parentElement), ownMatrix(el)));
    return f;
  };
  const markerOrient = (s) => (s === 'auto' || s === 'auto-start-reverse' ? s : num(s, 0));
  const markerPrim = (p) => ({
    kind: p.kind, tag: p.tag, cls: p.cls, geom: p.geom, m: p.m, bbox: p.bbox,
    fill: p.fill, fill_a: p.fill_a, fill_approx: p.fill_approx, ...(p.fill_grad ? { fill_grad: p.fill_grad } : {}),
    stroke: p.stroke, stroke_a: p.stroke_a, stroke_approx: p.stroke_approx, ...(p.stroke_grad ? { stroke_grad: p.stroke_grad } : {}),
    stroke_w: p.stroke_w, dash: p.dash,
  });
  const markerDef = (marker, base) => {
    const attr = (name) => marker.getAttribute(name);
    const vb = (attr('viewBox') || '').trim().split(/[\s,]+/).map(Number);
    const ctx = { ...base, rootInv: null, op: 1, br: 1, anc: [], inMarker: true, mOf: markerMatrixOf(marker), unitOf: () => null };
    return {
      viewBox: vb.length === 4 && vb.every(Number.isFinite) ? vb.map(r3) : null,
      refX: r3(num(attr('refX'), 0)), refY: r3(num(attr('refY'), 0)),
      w: r3(num(attr('markerWidth'), 3)), h: r3(num(attr('markerHeight'), 3)),
      units: attr('markerUnits') === 'userSpaceOnUse' ? 'userSpaceOnUse' : 'strokeWidth',
      orient: markerOrient(attr('orient')),
      prims: [...marker.children].flatMap((ch) => walk(ch, ctx)).filter((p) => MARKER_SHAPES.has(p.kind)).map(markerPrim),
    };
  };
  const markersFor = (root, prims, base) => {
    const used = new Set(prims.flatMap((p) => [p.marker_start, p.marker_end]).filter(Boolean));
    return Object.fromEntries([...root.querySelectorAll('marker')]
      .map((el) => [stripId(el.getAttribute('id')), el])
      .filter(([id]) => used.has(id))
      .map(([id, el]) => [id, markerDef(el, base)]));
  };

  // -- the rendered diagram's db --
  // A data URI cut after its header: an embedded picture travels once, as
  // the image prim's png, not again wherever its source is repeated.
  const cutData = (s) => (s.startsWith('data:') ? s.slice(0, s.indexOf(',') + 1) : s);
  const jsonSafe = (x, stack) => {
    if (typeof x === 'string') return cutData(x);
    if (x === null || typeof x === 'boolean') return x;
    if (typeof x === 'number') return Number.isFinite(x) ? x : null;
    if (typeof x !== 'object' || stack.includes(x) || stack.length > 12 || x instanceof Node) return undefined;
    const inner = [...stack, x];
    if (Array.isArray(x) || x instanceof Set) return [...x].map((v) => { const s = jsonSafe(v, inner); return s === undefined ? null : s; });
    const entries = x instanceof Map ? [...x.entries()] : Object.entries(x);
    return Object.fromEntries(entries.map(([k, v]) => [String(k), jsonSafe(v, inner)]).filter(([, v]) => v !== undefined));
  };
  const dbOf = (diagram) => {
    try {
      if (!diagram || !diagram.db || typeof diagram.db.getData !== 'function') return null;
      const d = diagram.db.getData();
      if (!d || (!Array.isArray(d.nodes) && !Array.isArray(d.edges))) return null;
      return { nodes: jsonSafe(d.nodes || [], []) || [], edges: jsonSafe(d.edges || [], []) || [] };
    } catch (e) {
      return null;
    }
  };
  // mermaid.render does not hand back the Diagram it parsed and drew. Its
  // constructor assigns `this.db = db` after `type` and `text`; while the
  // render runs, a setter for `db` on Object.prototype sees that assignment
  // and turns it into the ordinary own property it would have been. Parsing
  // again instead would advance module-level id counters (classDiagram's
  // "classId-A-0"), so ids in the db would no longer match the svg.
  const renderCapturingDiagram = async (render) => {
    const seen = [];
    Object.defineProperty(Object.prototype, 'db', {
      configurable: true,
      set(v) {
        Object.defineProperty(this, 'db', { value: v, writable: true, enumerable: true, configurable: true });
        if (typeof this.type === 'string' && typeof this.text === 'string') seen.push(this);
      },
    });
    try {
      const out = await render();
      return { ...out, diagram: seen.filter((d) => d.renderer && d.parser).at(-1) || null };
    } finally {
      delete Object.prototype.db;
    }
  };

  // -- render --
  const { mermaid, 'mermaid-zenuml': zenuml, elkLayouts } = globalThis;
  await Promise.all(Array.from(document.fonts, (font) => font.load()));
  if (zen) await mermaid.registerExternalDiagrams([zenuml]);
  mermaid.registerLayoutLoaders(elkLayouts);
  if (tidy !== null) {
    // Each module becomes a blob whose imports name the blobs of its own imports.
    const blobs = {};
    const blobOf = (file) => (blobs[file] ??= URL.createObjectURL(new Blob(
      [tidy.modules[file].text.replace(/(from\s*|import\()\s*"(\.[^"]+)"/g, (m, pre, spec) => `${pre}"${blobOf(tidy.modules[file].deps[spec])}"`)],
      { type: 'text/javascript' })));
    mermaid.registerLayoutLoaders((await import(blobOf(tidy.entry))).default);
  }
  if (packs.length > 0) mermaid.registerIconPacks(packs.map(([name, pack]) => ({ name, loader: () => globalThis.__m2dIconPack(pack) })));
  mermaid.initialize({ startOnLoad: false, ...config });
  globalThis.__m2dReseed();
  const rendered = await renderCapturingDiagram(async () => {
    try {
      const { svg } = await mermaid.render(svgId, code, container);
      return { svg };
    } catch (e) {
      return { error: errMessage(e) };
    }
  });
  if (rendered.error !== undefined) return { ok: false, error: { message: rendered.error, kind: 'syntax' } };
  // Every render builds a Diagram, so seeing none means the capture no
  // longer fits this Mermaid: say so instead of returning a drawing without
  // its units.
  if (!rendered.diagram) return { ok: false, error: { message: 'could not read the diagram Mermaid drew (its internals have changed)', kind: 'bridge' } };
  container.innerHTML = rendered.svg;
  await document.fonts.ready;
  const root = container.querySelector('svg');
  if (!root) return { ok: false, error: { message: 'Mermaid produced no svg element', kind: 'bridge' } };

  try {
    const type = rendered.diagram ? rendered.diagram.type : null;
    const db = dbOf(rendered.diagram);
    const pngs = await picturesIn(root);
    const vb = root.viewBox && root.viewBox.baseVal && root.viewBox.baseVal.width > 0
      ? [root.viewBox.baseVal.x, root.viewBox.baseVal.y, root.viewBox.baseVal.width, root.viewBox.baseVal.height]
      : [0, 0, root.width.baseVal.value, root.height.baseVal.value];
    const childText = (tag) => { const c = [...root.children].find((n) => n.tagName.toLowerCase() === tag); return c ? c.textContent : null; };
    const serial = new Map([...root.querySelectorAll('*')].map((el, k) => [el, k + 1]).concat([[root, 0]]));
    const rootInv = rootInvOf(root);
    const base = { root, serial, pngs, inline: false, unitOf: unitIndex(db) };
    const ctx = { ...base, rootInv, op: 1, br: 1, anc: [], mOf: (el) => matrixOf(rootInv, el) };
    const prims = [...root.children].flatMap((ch) => walk(ch, ctx)).map((p, i) => ({ i, ...p }));
    return {
      ok: true,
      type,
      db,
      role: root.getAttribute('aria-roledescription'),
      viewBox: vb.map(r3),
      title: childText('title'),
      desc: childText('desc'),
      ...(wantSvg ? { svg: rendered.svg } : {}),
      prims,
      markers: markersFor(root, prims, base),
    };
  } catch (e) {
    return { ok: false, error: { message: `bridge walker: ${errMessage(e)}${e && e.stack ? `\n${e.stack}` : ''}`, kind: 'bridge' } };
  }
}

// ---- entry point ------------------------------------------------------------

main(process.argv.slice(2), process.env).catch((e) => {
  process.stderr.write(`mermaid_bridge: ${e.message}\n`);
  process.exitCode = e.exitCode || 1;
});
