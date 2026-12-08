// Fast checks of the table finder behind PDF -> Word (no browser, no build): node --test tests/
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { findRules, findTables, assignItems } from '../src/lib/tables.js';

// A white RGBA bitmap (1 px per pt) with black 1 px lines / filled boxes drawn on it.
function bitmap(w, h, draw) {
  const data = new Uint8ClampedArray(w * h * 4).fill(255);
  const ink = (x, y) => { const i = (y * w + x) * 4; data[i] = data[i + 1] = data[i + 2] = 0; };
  draw({
    hline: (y, x0, x1) => { for (let x = x0; x <= x1; x++) ink(x, y); },
    vline: (x, y0, y1) => { for (let y = y0; y <= y1; y++) ink(x, y); },
    box: (x0, y0, x1, y1) => { for (let y = y0; y <= y1; y++) for (let x = x0; x <= x1; x++) ink(x, y); },
  });
  return { data, w, h };
}
const tablesIn = ({ data, w, h }) => findTables(findRules(data, w, h, 1));
const rule = { h: (y, x0, x1) => ({ y, x0, x1 }), v: (x, y0, y1) => ({ x, y0, y1 }) };

test('a 3 x 2 ruled grid is one table with 2 rows of 3 cells, on the drawn lines', () => {
  const b = bitmap(200, 120, ({ hline, vline }) => {
    for (const y of [20, 50, 80]) hline(y, 10, 190);
    for (const x of [10, 70, 130, 190]) vline(x, 20, 80);
  });
  const [t, ...more] = tablesIn(b);
  assert.equal(more.length, 0);
  assert.deepEqual(t.rows.map((r) => r.length), [3, 3]);
  // A 1 px line at pixel 10 covers 10..11: its centre is 10.5.
  assert.deepEqual([t.x0, t.y0, t.x1, t.y1], [10.5, 20.5, 190.5, 80.5]);
});

test('a solid filled box or a lone frame is not a table', () => {
  assert.equal(tablesIn(bitmap(200, 120, ({ box }) => box(20, 20, 150, 90))).length, 0);
  const frame = bitmap(200, 120, ({ hline, vline }) => {
    hline(10, 10, 190); hline(100, 10, 190); vline(10, 10, 100); vline(190, 10, 100);
  });
  assert.equal(tablesIn(frame).length, 0);
});

test('a title row without inner column lines is one cell spanning the columns', () => {
  const t = findTables({
    h: [rule.h(0, 0, 300), rule.h(20, 0, 300), rule.h(40, 0, 300)],
    v: [rule.v(0, 0, 40), rule.v(300, 0, 40), rule.v(100, 20, 40), rule.v(200, 20, 40)],
  })[0];
  assert.deepEqual(t.rows.map((r) => r.map((c) => [c.c0, c.c1])), [[[0, 3]], [[0, 1], [1, 2], [2, 3]]]);
});

test('a cell with no line above it continues the cell above (merged down)', () => {
  const t = findTables({
    h: [rule.h(0, 0, 200), rule.h(30, 100, 200), rule.h(60, 0, 200)], // middle line only on the right
    v: [rule.v(0, 0, 60), rule.v(100, 0, 60), rule.v(200, 0, 60)],
  })[0];
  const [left0, left1] = [t.rows[0][0], t.rows[1][0]];
  assert.ok(left1.mergeUp && left1.master === left0 && left0.y1 === 60);
  assert.ok(!t.rows[1][1].mergeUp);
});

test('text goes into its cell; the innermost table wins; text across a column line stays outside', () => {
  const outer = findTables({ h: [rule.h(0, 0, 400), rule.h(20, 0, 400), rule.h(300, 0, 400)], v: [rule.v(0, 0, 300), rule.v(400, 0, 300)] });
  const inner = findTables({ h: [rule.h(100, 50, 350), rule.h(130, 50, 350), rule.h(160, 50, 350)], v: [rule.v(50, 100, 160), rule.v(150, 100, 160), rule.v(350, 100, 160)] });
  const item = (str, x, y, w) => ({ str, x, y, w, size: 10, ascent: 0.8 });
  const label = item('Position:', 55, 112, 40); // its tall glyphs touch the line above: still in the cell
  const across = item('a long line across the column rule', 60, 145, 200);
  const outside = item('Notes', 10, 250, 30);
  const { tables, rest } = assignItems([...outer, ...inner], [label, across, outside]);
  assert.deepEqual(tables[1].rows[0][0].items, [label]);
  assert.deepEqual(tables[0].rows[1][0].items, [outside]);
  assert.deepEqual(rest, [across]);
});
