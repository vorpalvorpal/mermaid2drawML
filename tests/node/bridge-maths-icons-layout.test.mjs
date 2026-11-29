// The bridge (inst/node/mermaid_bridge.js): maths as one run (rule M1), the
// `logos` icon pack in an architecture diagram and the tidy-tree layout (N1).
//
// M1: a <math> element in an HTML label is ONE run: `t` is its text content,
// `math` the element serialised with XMLSerializer (a string starting
// "<math"); size, colour and the rest are as for a text run at that place.
// Nothing inside <math> makes other runs. Labels without maths have no
// `math` field on any run.
//
// N1: with @iconify-json/logos installed, `logos:aws-lambda` draws the icon,
// not Mermaid's "?" placeholder (an unknown icon name draws the placeholder:
// the two are told apart by their shapes). With @mermaid-js/layout-tidy-tree
// installed, `layout: tidy-tree` in the front matter lays a mindmap out
// differently from the default layout, and the bridge reports no error.
//
// Interface reading: a result with an error has `ok` false and an `error`
// field; a good one has `ok` true and no `error`.
//
// Run with the dev Node directory:
//   M2D_NODE_DIR=<dir> PUPPETEER_EXECUTABLE_PATH=<chrome> node --test tests/node/
// These tests do not skip when the two new packages are missing: they fail.
import { describe, it, before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { skipReason, runBridge, parseOut } from './harness.mjs';

const FLOW_MATHS = String.raw`flowchart LR
  A["$$x^2$$"] -->|"Solve: $$\sqrt{2+2}$$"| B
`;
const FLOW_PLAIN = `flowchart LR
  A[Alpha] -->|go| B[Beta]
`;
const SEQ_MATHS = String.raw`sequenceDiagram
  Alice->>Bob: Solve $$x^2$$ now
`;
const ARCH_LAMBDA = `architecture-beta
  service fn(logos:aws-lambda)[Lambda]
`;
const ARCH_UNKNOWN = `architecture-beta
  service fn(nopack:no-such-icon)[Lambda]
`;
const MINDMAP_BODY = `mindmap
  root((Root))
    Alpha
      A1
      A2
      A3
    Beta
      B1
    Gamma
      G1
      G2
`;
const MINDMAP_TIDY = `---
config:
  layout: tidy-tree
---
${MINDMAP_BODY}`;

// ---- helpers -----------------------------------------------------------------
const isText = (p) => p.kind === 'text';
const textRuns = (res) => res.prims.filter(isText).flatMap((p) => p.rows.flatMap((r) => r.runs));
const mathRuns = (res) => textRuns(res).filter((r) => 'math' in r);
const rowTexts = (res) => res.prims.filter(isText).flatMap((p) => p.rows.map((r) => r.runs));
const inlineShapes = (res) => res.prims.filter((p) => p.inline === true);
// The placeholder for an icon Mermaid cannot find is a frame and a "?" text; a real icon is paths.
const placeholderText = (res) => res.prims.filter(isText).filter((p) => primText(p).trim() === '?');
// What an icon looks like, apart from where it is.
const shapeSignature = (res) => JSON.stringify(inlineShapes(res).map((p) => [p.kind, p.tag, p.geom]));
const iconPaths = (res) => inlineShapes(res).filter((p) => p.kind === 'path');
const textBoxes = (res) =>
  res.prims.filter(isText).map((p) => [primText(p), ...p.bbox.map((v) => Math.round(v))].join(':')).sort();
const primText = (p) => p.rows.map((r) => r.runs.map((x) => x.t).join('')).join(' ');
const boxesByText = (res) => {
  const out = new Map();
  for (const p of res.prims.filter(isText)) out.set(primText(p), p.bbox);
  return out;
};

describe('bridge: maths runs (M1)', { skip: skipReason }, () => {
  let tmp, flow, plain, seq;

  before(() => {
    tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'm2d-maths-'));
    const write = (name, src) => {
      const f = path.join(tmp, name + '.mmd');
      fs.writeFileSync(f, src);
      return f;
    };
    [flow, plain, seq] = parseOut(runBridge([
      write('flow', FLOW_MATHS), write('plain', FLOW_PLAIN), write('seq', SEQ_MATHS)]));
  });
  after(() => { if (tmp) fs.rmSync(tmp, { recursive: true, force: true }); });

  it('renders the three diagrams', () => {
    for (const r of [flow, plain, seq]) assert.equal(r.ok, true, JSON.stringify(r.error));
  });

  it('a node label $$x^2$$ is one run with `math` starting <math, and `t` "x2"', () => {
    const node = flow.prims.filter(isText).find((p) => p.rows.some((r) => r.runs.some((x) => x.math)
      && !r.runs.some((x) => /Solve/.test(x.t))));
    assert.ok(node, 'a text prim holding the node formula');
    assert.equal(node.rows.length, 1);
    assert.equal(node.rows[0].runs.length, 1, `one run, got ${JSON.stringify(node.rows[0].runs.map((r) => r.t))}`);
    const [run] = node.rows[0].runs;
    assert.equal(typeof run.math, 'string');
    assert.ok(run.math.startsWith('<math'), run.math.slice(0, 40));
    assert.equal(run.t, 'x2');
    assert.ok(run.math.endsWith('</math>'));
  });

  it('the formula run has the size, colour and the other fields of a text run', () => {
    const [run] = mathRuns(flow).filter((r) => r.t === 'x2');
    assert.ok(run);
    assert.ok(Number.isFinite(run.size) && run.size > 0);
    assert.match(run.color, /^#[0-9A-Fa-f]{6}$/);
    for (const k of ['bold', 'italic', 'underline', 'alpha', 'family']) assert.ok(k in run, k);
  });

  it('an edge label mixing text and maths gives text run(s), then one maths run, in order', () => {
    const row = rowTexts(flow).find((runs) => runs.some((r) => /Solve/.test(r.t)));
    assert.ok(row, 'a row holding "Solve"');
    const at = row.findIndex((r) => r.math);
    assert.ok(at > 0, `maths after the text, runs: ${JSON.stringify(row.map((r) => r.t))}`);
    assert.equal(row.filter((r) => r.math).length, 1);
    assert.match(row.slice(0, at).map((r) => r.t).join(''), /^Solve:\s*$/);
    assert.equal(row[at].t, '2+2');
    assert.ok(row[at].math.startsWith('<math'));
    assert.ok(row.slice(0, at).every((r) => !('math' in r)));
    // nothing inside <math> makes other runs: no run after it, no stray "2", "+" or root sign
    assert.equal(row.length, at + 1);
  });

  it('a sequence message mixing text and maths gives text, one maths run and text, in order', () => {
    const row = rowTexts(seq).find((runs) => runs.some((r) => r.math));
    assert.ok(row, 'a row holding the formula');
    const at = row.findIndex((r) => r.math);
    assert.equal(row.filter((r) => r.math).length, 1);
    assert.match(row.slice(0, at).map((r) => r.t).join(''), /Solve/);
    assert.equal(row[at].t, 'x2');
    assert.ok(row[at].math.startsWith('<math'));
    assert.match(row.slice(at + 1).map((r) => r.t).join(''), /now/);
  });

  it('the row box covers the formula as the browser drew it', () => {
    const withMath = flow.prims.filter(isText).flatMap((p) => p.rows).filter((r) => r.runs.some((x) => x.math));
    assert.equal(withMath.length, 2, 'two rows hold a formula');
    for (const p of flow.prims.filter(isText)) {
      for (const r of p.rows) {
        if (!r.runs.some((x) => x.math)) continue;
        assert.ok(Array.isArray(r.bbox) && r.bbox.length === 4 && r.bbox.every(Number.isFinite));
        assert.ok(r.bbox[2] > 0 && r.bbox[3] > 0, `row box ${r.bbox}`);
      }
    }
  });

  it('labels without maths have no `math` field on any run', () => {
    assert.ok(textRuns(plain).length >= 3);
    for (const r of textRuns(plain)) assert.equal('math' in r, false, JSON.stringify(r));
  });

  it('runs of the maths diagram that are not formulas have no `math` field', () => {
    for (const r of textRuns(flow)) {
      if (/^(Solve:\s*|B)$/.test(r.t)) assert.equal('math' in r, false, JSON.stringify(r.t));
    }
  });
});

describe('bridge: logos icons and the tidy-tree layout (N1)', { skip: skipReason }, () => {
  let tmp, lambda, unknown, mind, tidy;

  before(() => {
    tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'm2d-n1-'));
    const write = (name, src) => {
      const f = path.join(tmp, name + '.mmd');
      fs.writeFileSync(f, src);
      return f;
    };
    [lambda, unknown, mind, tidy] = parseOut(runBridge([
      write('lambda', ARCH_LAMBDA), write('unknown', ARCH_UNKNOWN),
      write('mind', MINDMAP_BODY), write('tidy', MINDMAP_TIDY)]));
  });
  after(() => { if (tmp) fs.rmSync(tmp, { recursive: true, force: true }); });

  it('renders the architecture diagrams', () => {
    assert.equal(lambda.ok, true, JSON.stringify(lambda.error));
    assert.equal(unknown.ok, true, JSON.stringify(unknown.error));
    assert.ok(inlineShapes(unknown).length > 0, 'the unknown icon is drawn as inline shapes');
    assert.equal(iconPaths(unknown).length, 0, 'the placeholder has no icon paths');
    assert.ok(placeholderText(unknown).length > 0, 'the placeholder holds a "?" text');
  });

  it('logos:aws-lambda draws a real icon (paths), not the "?" placeholder an unknown icon gets', () => {
    assert.equal(placeholderText(lambda).length, 0, 'a "?" placeholder was drawn: the logos pack is not registered');
    assert.ok(iconPaths(lambda).length > 0, 'the icon is drawn as inline paths');
    assert.notEqual(shapeSignature(lambda), shapeSignature(unknown));
  });

  it('the tidy-tree mindmap renders without an error', () => {
    assert.equal(mind.ok, true, JSON.stringify(mind.error));
    assert.equal(tidy.ok, true, JSON.stringify(tidy.error));
    assert.equal('error' in tidy, false);
    assert.ok(tidy.prims.filter(isText).length >= 10, 'every node drawn');
  });

  it('layout: tidy-tree lays the mindmap out differently from the default layout', () => {
    const a = boxesByText(mind);
    const b = boxesByText(tidy);
    assert.deepEqual([...b.keys()].sort(), [...a.keys()].sort(), 'the same nodes');
    const moved = [...a.keys()].filter((k) => {
      const [p, q] = [a.get(k), b.get(k)];
      return p.some((v, i) => Math.abs(v - q[i]) > 1);
    });
    assert.ok(moved.length > 0, 'no node moved: the layout fell back silently');
    assert.notDeepEqual(textBoxes(mind), textBoxes(tidy));
  });
});
