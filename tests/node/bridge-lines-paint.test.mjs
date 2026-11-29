// The bridge's report of how lines are drawn (rules L1, L2 and L7 of
// contract-lines.md): a stroked prim reports `cap` ("butt" | "round" |
// "square", the computed stroke-linecap) and `join` ("miter" | "round" |
// "bevel"; "miter-clip" and "arcs" count as "miter") with `miter_limit` (the
// computed stroke-miterlimit, a number) for a miter; an inline HTML element
// contributes a background rectangle only for client rects of non-zero size.
//
// Interface readings (the spec leaves them open):
//  - `cap`, `join` and `miter_limit` are fields of the prim, beside `dash`
//    and `stroke_w`; `miter_limit` is reported for every stroked prim (a
//    number, 4 by default) and the tests read it only where join is "miter".
//  - the inline element of L7 is the `span.edgeLabel` Mermaid 11 puts around
//    an edge label's <p>; its prim is the html rect with tag "span".
//
// Run: M2D_NODE_DIR=<dir with node_modules> node --test tests/node/bridge-lines-paint.test.mjs
import { describe, it, before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { skipReason, runBridge, parseOut } from './harness.mjs';

// linkStyle 0: red, 3 px, round caps, bevel joins, dashes 6 4.
// A: plain (all defaults). B: square caps, round joins, 6 px blue border.
// C: miter-clip joins (counts as miter) with a miter limit of 2.
const FLOW = `flowchart LR
  A[Alpha] -->|go on| B[Beta]
  A -.-> C[Gamma]
  linkStyle 0 stroke:#f00,stroke-width:3px,stroke-linecap:round,stroke-linejoin:bevel,stroke-dasharray:6 4
  style B stroke:#00f,stroke-width:6px,stroke-linejoin:round,stroke-linecap:square
  style C stroke:#080,stroke-width:4px,stroke-linejoin:miter-clip,stroke-miterlimit:2
`;

const isNum = (x) => typeof x === 'number' && Number.isFinite(x);
const ancCls = (p, re) => (p.anc || []).some((a) => re.test(a.cls || ''));

describe('bridge: lines and paint (L1, L2, L7)', { skip: skipReason }, () => {
  let tmp, flow;
  before(() => {
    tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'm2d-lines-'));
    const f = path.join(tmp, 'flow.mmd');
    fs.writeFileSync(f, FLOW);
    flow = parseOut(runBridge([f]))[0];
  });
  after(() => { if (tmp) fs.rmSync(tmp, { recursive: true, force: true }); });

  const links = () => flow.prims.filter((p) => p.kind === 'path' && /flowchart-link/.test(p.cls));
  const styled = () => links().find((p) => p.stroke === '#FF0000');
  const dotted = () => links().find((p) => /edge-pattern-dotted/.test(p.cls));
  // The node shapes in document order: A, B, C (not html, drawn rects).
  const nodeRects = () => flow.prims.filter((p) => p.kind === 'rect' && !p.html && /label-container/.test(p.cls));

  describe('L1: cap', () => {
    it('reports the computed stroke-linecap of an edge', () => {
      assert.equal(styled().cap, 'round');
    });
    it('reports "butt" for a prim that sets nothing', () => {
      assert.equal(dotted().cap, 'butt');
      assert.equal(nodeRects()[0].cap, 'butt');
    });
    it('reports "square" for a node border styled so', () => {
      assert.equal(nodeRects()[1].cap, 'square');
    });
    it('keeps dash as the dash array in root px', () => {
      assert.deepEqual(styled().dash, [6, 4]);
    });
  });

  describe('L2: join and miter limit', () => {
    it('reports "bevel" for an edge styled so, "round" for a node, "miter" for the default', () => {
      assert.equal(styled().join, 'bevel');
      assert.equal(nodeRects()[1].join, 'round');
      assert.equal(nodeRects()[0].join, 'miter');
      assert.equal(dotted().join, 'miter');
    });
    it('reports the default miter limit 4 as a number', () => {
      const a = nodeRects()[0];
      assert.ok(isNum(a.miter_limit), `miter_limit ${a.miter_limit}`);
      assert.equal(a.miter_limit, 4);
    });
    it('counts miter-clip as miter and reports the styled limit', () => {
      const c = nodeRects()[2];
      assert.equal(c.join, 'miter');
      assert.equal(c.miter_limit, 2);
    });
  });

  describe('L7: only painted backgrounds are boxes', () => {
    const labelRects = () => flow.prims.filter(
      (p) => p.kind === 'rect' && p.html && ancCls(p, /edgeLabels/));
    it('gives the span.edgeLabel around the label no rectangle', () => {
      const spans = labelRects().filter((p) => p.tag === 'span');
      assert.equal(spans.length, 0, 'an inline span holding only a block paints nothing');
    });
    it('keeps the label background (div.labelBkg) and the paragraph, which paint', () => {
      const tags = labelRects().map((p) => p.tag).sort();
      assert.deepEqual(tags, ['div', 'p']);
      for (const p of labelRects()) {
        assert.ok(p.bbox[2] > 0 && p.bbox[3] > 0, 'non-zero box');
        assert.ok(p.fill_a > 0);
      }
    });
  });
});
