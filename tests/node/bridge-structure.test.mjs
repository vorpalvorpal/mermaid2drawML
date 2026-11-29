// The bridge's part of contract-structure.md: S5 (the gap for an inline icon
// is a space run of its own with `spacing`), S6 (`fill_rule` on a filled path
// or polygon) and S11 (a prim wholly outside the viewBox is not reported; one
// partly inside is reported whole).
//
// Interface readings (the spec leaves them open):
//  - S5: a run is { t, bold, ..., spacing }; `spacing` (px) only on a space
//    run that carries a gap; no other run, and no run of an ordinary label,
//    has the field. The row keeps no `spacing` of its own here.
//  - S6: `fill_rule` is a field of every prim with a fill, of kind "path" or
//    "poly" at least ("nonzero" when the CSS says nothing).
//  - S11: the bridge has no raw-SVG route, and no diagram I could find draws a
//    prim wholly outside its viewBox (a themeCSS transform grows the viewBox;
//    ZenUML's comment in zenuml-008 starts inside it), so the wholly-outside
//    half is the invariant "no reported prim lies wholly outside the
//    viewBox" over several diagrams, which holds from the day the bridge
//    drops such prims; the partly-inside half is a real check.
//
// Run: M2D_NODE_DIR=<dir with node_modules> node --test tests/node/bridge-structure.test.mjs
import { describe, it, before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { skipReason, runBridge, parseOut } from './harness.mjs';

const ICON = `flowchart TD
    B["fa:fa-twitter for peace"]
    B-->C[fa:fa-ban forbidden]
    B-->D(fa:fa-spinner)
    B-->E(A fa:fa-camera-retro perhaps?)
`;
const PLAIN = `flowchart LR
  A[Start here] --> B[Done now]
`;
const SHAPES = `flowchart LR
  A[[Sub]] --> B[(Data)]
  B --> C[Plain]
`;
const ZEN = `zenuml
    // 1. assign a variable from a sync message.
    a = A.SyncMessage()

    // 1.1. optionally give the variable a type
    SomeType a = A.SyncMessage()

    // 2. use return keyword
    A.SyncMessage() {
    return result
    }

    // 3. use @return or @reply annotator on an async message
    @return
    A->B: result
`;
const THEME = JSON.stringify({ themeCSS: '.label-container { fill-rule: evenodd; }' });

const rowText = (row) => row.runs.map((r) => r.t).join('');
const texts = (res) => res.prims.filter((p) => p.kind === 'text');
const rows = (res) => texts(res).flatMap((p) => p.rows);
const filled = (res) => res.prims.filter((p) => (p.kind === 'path' || p.kind === 'poly') && p.fill);
const outside = (vb, b) => {
  const [x, y, w, h] = b;
  return x + w <= vb[0] || x >= vb[0] + vb[2] || y + h <= vb[1] || y >= vb[1] + vb[3];
};

describe('bridge: structure (S5, S6, S11)', { skip: skipReason }, () => {
  let tmp, icon, plain, shapes, zen, shapesEvenodd;

  before(() => {
    tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'm2d-structure-'));
    const write = (name, src) => {
      const f = path.join(tmp, name);
      fs.writeFileSync(f, src);
      return f;
    };
    const files = [write('icon.mmd', ICON), write('plain.mmd', PLAIN),
                   write('shapes.mmd', SHAPES), write('zen.mmd', ZEN)];
    [icon, plain, shapes, zen] = parseOut(runBridge(files));
    [shapesEvenodd] = parseOut(runBridge(['--config', write('theme.json', THEME), files[2]]));
  });
  after(() => { if (tmp) fs.rmSync(tmp, { recursive: true, force: true }); });

  describe('S5: the gap for an inline icon', () => {
    it('reports the icon gap in "A fa:fa-camera-retro perhaps?" as a space run with spacing', () => {
      const row = rows(icon).find((r) => rowText(r).replace(/\s+/g, '') === 'Aperhaps?');
      assert.ok(row, `rows: ${rows(icon).map(rowText)}`);
      assert.deepEqual(row.runs.map((r) => r.t), ['A', ' ', 'perhaps?']);
      const gap = row.runs[1];
      assert.equal(typeof gap.spacing, 'number');
      // the browser leaves about 23 px; a space is about 4-5 px wide
      assert.ok(gap.spacing > 5 && gap.spacing < 40, `spacing ${gap.spacing}`);
      assert.equal(row.runs[0].spacing, undefined);
      assert.equal(row.runs[2].spacing, undefined);
    });

    it('keeps the words on either side as runs of their own, in the same face', () => {
      const row = rows(icon).find((r) => rowText(r).replace(/\s+/g, '') === 'Aperhaps?');
      assert.equal(row.runs.length, 3, `runs: ${JSON.stringify(row.runs.map((r) => r.t))}`);
      const [a, , b] = row.runs;
      assert.equal(a.size, b.size);
      assert.equal(a.family, b.family);
    });

    it('reports no such run for an ordinary label', () => {
      for (const r of rows(plain)) {
        for (const run of r.runs) {
          assert.equal(run.spacing, undefined, `${rowText(r)}: ${JSON.stringify(run)}`);
          assert.ok(run.t.trim() !== '', `${rowText(r)} has a space-only run`);
        }
      }
    });

    it('reports no spacing on the other rows of the icon diagram either', () => {
      for (const r of rows(icon).filter((x) => !/camera|perhaps/.test(rowText(x)))) {
        for (const run of r.runs) assert.equal(run.spacing, undefined, `${rowText(r)}`);
      }
    });
  });

  describe('S6: fill_rule', () => {
    it('reports "nonzero" on a filled subroutine polygon and cylinder paths by default', () => {
      const f = filled(shapes);
      assert.ok(f.length >= 2, `filled prims: ${f.map((p) => p.kind)}`);
      for (const p of f) assert.equal(p.fill_rule, 'nonzero', `${p.kind} ${p.cls}`);
    });

    it('reports the computed fill-rule: "evenodd" when the CSS says so', () => {
      const f = filled(shapesEvenodd);
      assert.ok(f.length >= 2);
      for (const p of f) assert.equal(p.fill_rule, 'evenodd', `${p.kind} ${p.cls}`);
    });
  });

  describe('S11: what the browser clipped is not drawn', () => {
    it('reports no prim wholly outside the viewBox', () => {
      for (const res of [zen, icon, plain, shapes]) {
        for (const p of res.prims) {
          assert.ok(!outside(res.viewBox, p.bbox),
            `${res.type} ${p.kind} ${p.tag} ${JSON.stringify(p.bbox)} outside ${JSON.stringify(res.viewBox)}`);
        }
      }
    });

    it('reports the zenuml comment that runs out of the viewBox whole', () => {
      const t = texts(zen).find((p) => p.rows.some((r) => /^3\. use @return/.test(rowText(r))));
      assert.ok(t, `texts: ${texts(zen).map((p) => p.rows.map(rowText))}`);
      const [x, , w] = t.bbox;
      const right = zen.viewBox[0] + zen.viewBox[2];
      assert.ok(x < right && x + w > right, `box ${JSON.stringify(t.bbox)}, viewBox ${JSON.stringify(zen.viewBox)}`);
      assert.ok(w > 300, `width ${w}`);
    });
  });
});
