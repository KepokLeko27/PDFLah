// Finds tables drawn on a PDF page (ruling lines) so PDF -> Word can turn them into real, fillable Word tables.
// Works on the page picture without text (pdfLayout's background render), so it doesn't matter how the PDF
// drew the lines (strokes, thin filled rectangles, cell borders...).

const DARK = 185; // luminance below this counts as "ink" (black, grey and coloured rules; not light fills)
const MIN_LEN = 10; // pt: shorter runs are glyph-like specks, not table rules
const TOL = 2.5; // pt: lines closer than this are the same rule; ends this close still meet

/**
 * Thin horizontal and vertical rules on an RGBA bitmap rendered at `scale` px per pt.
 * Returns { h: [{ y, x0, x1 }], v: [{ x, y0, y1 }] } in points.
 */
export function findRules(data, width, height, scale) {
  const ink = new Uint8Array(width * height);
  for (let p = 0, i = 0; p < ink.length; p++, i += 4) {
    ink[p] = 0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2] < DARK ? 1 : 0;
  }
  // A rule is thin: ink here, but no ink a little way off to at least one side. That keeps solid areas
  // (photos, filled boxes) from turning into rules except along their edges.
  const off = Math.max(2, Math.round(2 * scale));
  const minRun = MIN_LEN * scale;
  const gap = Math.max(2, Math.round(1.5 * scale)); // a crossing rule interrupts a run for its width

  const scan = (outer, inner, at) => {
    const out = [];
    let open = [];
    for (let a = 0; a < outer; a++) {
      const runs = [];
      let start = -1, last = -1;
      for (let b = 0; b <= inner; b++) {
        const on = b < inner && at(a, b) && (!at(a - off, b) || !at(a + off, b));
        if (on) {
          if (start < 0 || b - last > gap) {
            if (start >= 0 && last - start + 1 >= minRun) runs.push([start, last]);
            start = b;
          }
          last = b;
        }
      }
      if (start >= 0 && last - start + 1 >= minRun) runs.push([start, last]);
      // Join with the runs of the previous row/column (a rule is 1-4 px thick).
      const next = [];
      for (const [s, e] of runs) {
        const seg = open.find((o) => o.lastA === a - 1 && Math.min(e, o.e) - Math.max(s, o.s) > 0.5 * Math.min(e - s, o.e - o.s));
        if (seg) {
          seg.sumA += a; seg.n++; seg.lastA = a; seg.s = Math.min(seg.s, s); seg.e = Math.max(seg.e, e);
          next.push(seg);
        } else {
          const n = { sumA: a, n: 1, lastA: a, s, e };
          out.push(n);
          next.push(n);
        }
      }
      open = next;
    }
    // Thick bars are filled shapes, not rules.
    return out.filter((r) => r.n <= 4 * scale).map((r) => ({ pos: (r.sumA / r.n + 0.5) / scale, a: r.s / scale, b: (r.e + 1) / scale }));
  };

  const inkAt = (x, y) => x >= 0 && y >= 0 && x < width && y < height && ink[y * width + x] === 1;
  const h = scan(height, width, (y, x) => inkAt(x, y)).map((r) => ({ y: r.pos, x0: r.a, x1: r.b }));
  const v = scan(width, height, (x, y) => inkAt(x, y)).map((r) => ({ x: r.pos, y0: r.a, y1: r.b }));
  return { h, v };
}

// Sorted positions, values closer than TOL merged into their average.
function cluster(values) {
  const sorted = [...values].sort((a, b) => a - b);
  const groups = [];
  for (const v of sorted) {
    const g = groups.at(-1);
    if (g && v - g.at(-1) <= TOL) g.push(v);
    else groups.push([v]);
  }
  return groups.map((g) => g.reduce((s, v) => s + v, 0) / g.length);
}

// How much of [a, b] the rules at `pos` cover (0..1).
function coverage(rules, pos, a, b) {
  const spans = rules.filter((r) => Math.abs(r.pos - pos) <= TOL && r.b > a && r.a < b).map((r) => [Math.max(a, r.a), Math.min(b, r.b)]).sort((p, q) => p[0] - q[0]);
  let covered = 0, end = a;
  for (const [s, e] of spans) {
    if (e <= end) continue;
    covered += e - Math.max(s, end);
    end = e;
  }
  return b > a ? covered / (b - a) : 0;
}

/**
 * Groups rules that cross or touch into grids, and splits each grid into cells.
 * Returns [{ x0, y0, x1, y1, xs, ys, rows: [[cell]] }] where a cell is
 * { r, c0, c1, x0, x1, y0, y1, mergeUp, master } (c1 exclusive; mergeUp: continues the cell above).
 */
export function findTables({ h, v }) {
  // Union-find over all rules: a horizontal and a vertical rule that meet belong to the same table.
  const all = [...h.map((r) => ({ kind: 'h', r })), ...v.map((r) => ({ kind: 'v', r }))];
  const parent = all.map((_, i) => i);
  const find = (i) => (parent[i] === i ? i : (parent[i] = find(parent[i])));
  for (let i = 0; i < h.length; i++) {
    for (let j = 0; j < v.length; j++) {
      const a = h[i], b = v[j];
      if (b.x >= a.x0 - TOL && b.x <= a.x1 + TOL && a.y >= b.y0 - TOL && a.y <= b.y1 + TOL) parent[find(i)] = find(h.length + j);
    }
  }
  const groups = new Map();
  all.forEach((e, i) => {
    const k = find(i);
    if (!groups.has(k)) groups.set(k, { h: [], v: [] });
    groups.get(k)[e.kind].push(e.r);
  });

  const tables = [];
  for (const g of groups.values()) {
    if (g.h.length < 2 || g.v.length < 2) continue;
    const xs = cluster(g.v.map((r) => r.x));
    const ys = cluster(g.h.map((r) => r.y));
    if (xs.length < 2 || ys.length < 2) continue;
    const hr = g.h.map((r) => ({ pos: r.y, a: r.x0, b: r.x1 }));
    const vr = g.v.map((r) => ({ pos: r.x, a: r.y0, b: r.y1 }));
    const hasV = (x, y0, y1) => coverage(vr, x, y0, y1) >= 0.7;
    const hasH = (y, x0, x1) => coverage(hr, y, x0, x1) >= 0.7;

    const rows = [];
    for (let r = 0; r < ys.length - 1; r++) {
      const [y0, y1] = [ys[r], ys[r + 1]];
      const row = [];
      let c0 = 0;
      for (let c = 1; c < xs.length; c++) {
        if (c === xs.length - 1 || hasV(xs[c], y0, y1)) {
          row.push({ r, c0, c1: c, x0: xs[c0], x1: xs[c], y0, y1 });
          c0 = c;
        }
      }
      rows.push(row);
    }
    // A cell with no rule above it continues the cell above (same columns): one tall Word cell.
    for (let r = 1; r < rows.length; r++) {
      for (const cell of rows[r]) {
        const above = rows[r - 1].find((a) => a.c0 === cell.c0 && a.c1 === cell.c1);
        if (above && !hasH(cell.y0, cell.x0, cell.x1)) {
          cell.mergeUp = true;
          cell.master = above.master || above;
          cell.master.y1 = cell.y1;
        }
      }
    }
    const cells = rows.flat().filter((c) => !c.mergeUp).length;
    if (cells < 2) continue; // a plain box around something is not a table
    tables.push({ x0: xs[0], x1: xs.at(-1), y0: ys[0], y1: ys.at(-1), xs, ys, rows });
  }
  return tables.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0);
}

/**
 * Puts each text item into the table cell it sits in. Items that lie across a cell's edge stay outside.
 * Returns { tables (cells get .items), rest: items not in any cell }.
 */
export function assignItems(tables, items) {
  const rest = [];
  for (const t of tables) for (const row of t.rows) for (const c of row) c.items = [];
  for (const it of items) {
    const cx = it.x + it.w / 2;
    const cy = it.y - it.size * 0.3;
    // A table drawn inside another table's cell: the inner (smallest) one owns its text.
    const area = (t) => (t.x1 - t.x0) * (t.y1 - t.y0);
    const t = tables.filter((t) => cx > t.x0 && cx < t.x1 && cy > t.y0 && cy < t.y1).sort((a, b) => area(a) - area(b))[0];
    const cell = t && t.rows.flat().find((c) => !c.mergeUp && cx > c.x0 && cx < c.x1 && cy > c.y0 && cy < (c.y1));
    // Across a column rule means it isn't cell text; tall glyphs touching the rule above or below are fine.
    const fits = cell && it.x >= cell.x0 - 2 && it.x + it.w <= cell.x1 + 2 && it.y <= cell.y1 + it.size * 0.3;
    if (fits) cell.items.push(it);
    else rest.push(it);
  }
  return { tables, rest };
}
