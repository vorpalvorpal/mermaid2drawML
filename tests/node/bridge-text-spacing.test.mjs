// The bridge (inst/node/mermaid_bridge.js): squeezed text (rule X4). Mermaid
// writes a C4 stereotype (`<<person>>`) with the SVG attribute `textLength`,
// which makes the browser change the gaps between characters so that the text
// is exactly that long. A row of such a text reports `spacing`: px per gap,
// negative when squeezed, (drawn length - natural length) / (characters - 1).
// Rows without the attribute report nothing.
//
// One bridge launch for both diagrams. Run with the dev Node directory:
//   M2D_NODE_DIR=<dir> PUPPETEER_EXECUTABLE_PATH=<chrome> node --test tests/node/
import { describe, it, before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { skipReason, runBridge, parseOut } from './harness.mjs';

const C4 = `C4Context
    title System Context
    Person(c, "Customer", "A user")
    System(s, "Banking System", "Core")
    System_Ext(m, "Mail", "Email")
    Rel(c, s, "Uses")
`;
const FLOW = `flowchart TB
  A[Start here] --> B{Decide<br/>now}
  B -- yes --> C[Done]
`;

const rowText = (row) => row.runs.map((r) => r.t).join('');
const isText = (p) => p.kind === 'text';
const rowsOf = (res) => res.prims.filter(isText).flatMap((p) => p.rows);

describe('bridge: squeezed text (textLength)', { skip: skipReason }, () => {
  let tmp, c4, flow;

  before(() => {
    tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'm2d-bridge-spacing-'));
    const write = (name, src) => {
      const f = path.join(tmp, name + '.mmd');
      fs.writeFileSync(f, src);
      return f;
    };
    [c4, flow] = parseOut(runBridge([write('c4', C4), write('flow', FLOW)]));
  });
  after(() => { if (tmp) fs.rmSync(tmp, { recursive: true, force: true }); });

  it('reports spacing, a finite number of px per gap, on a C4 stereotype row', () => {
    const stereo = rowsOf(c4).filter((r) => /^<<.+>>$/.test(rowText(r)));
    assert.ok(stereo.length >= 3, `stereotype rows: ${stereo.map(rowText)}`);
    for (const r of stereo) {
      assert.equal(typeof r.spacing, 'number', `${rowText(r)} has spacing`);
      assert.ok(Number.isFinite(r.spacing), `${rowText(r)}: ${r.spacing}`);
      // a gap changes by a fraction of a character, not by whole characters
      assert.ok(Math.abs(r.spacing) < 4, `${rowText(r)}: spacing ${r.spacing}`);
    }
  });

  it('reports a spacing that is not zero on at least one stereotype', () => {
    // Mermaid sets textLength from its own measure of the text, which is not
    // the browser's: the difference is spread over the gaps.
    const stereo = rowsOf(c4).filter((r) => /^<<.+>>$/.test(rowText(r)));
    assert.ok(stereo.some((r) => Math.abs(r.spacing) > 1e-6),
      `spacings: ${stereo.map((r) => r.spacing)}`);
  });

  it('reports nothing for rows of an ordinary text', () => {
    for (const r of rowsOf(flow)) {
      assert.equal(r.spacing, undefined, `${rowText(r)} has spacing ${r.spacing}`);
    }
  });

  it('reports nothing for the C4 rows that carry no textLength', () => {
    const plain = rowsOf(c4).filter((r) => ['Customer', 'Banking System', 'A user'].includes(rowText(r)));
    assert.ok(plain.length >= 3);
    for (const r of plain) assert.equal(r.spacing, undefined, rowText(r));
  });

  it('leaves the text measured as before: spacing does not change row boxes or runs', () => {
    // The attribute is removed to measure the natural length, then restored:
    // the row's drawn box is still the text's length (a stereotype row is wider
    // than zero) and its runs still concatenate to the label.
    for (const r of rowsOf(c4).filter((x) => /^<<.+>>$/.test(rowText(x)))) {
      assert.ok(r.bbox[2] > 10, `${rowText(r)} box ${r.bbox}`);
      assert.match(rowText(r), /^<<[a-z_]+>>$/);
    }
  });
});
