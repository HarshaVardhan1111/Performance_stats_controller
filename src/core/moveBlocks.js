// Moves whole process blocks to a new order in REF and every matching sheet.
// Each block keeps its rows together; values, styles and heights travel with
// them, and formulas everywhere are rewritten to follow the cells they used.

import { deepClone, normKey } from './text.js';
import { expandSharedFormulas, rewriteWorkbookFormulas } from './formulas.js';

/**
 * blocks: the process groups from readLayout (contiguous, in sheet order).
 * order: their start rows in the wanted order.
 */
export function planMove(blocks, order) {
  const byStart = new Map(blocks.map((b) => [b.startRow, b]));
  if (order.length !== blocks.length || new Set(order).size !== order.length || order.some((s) => !byStart.has(s))) {
    throw new Error('The new order must list every process exactly once.');
  }
  const regionStart = blocks[0].startRow;
  const regionEnd = blocks[blocks.length - 1].endRow;
  const map = new Map();
  const newStart = new Map();
  let cursor = regionStart;
  for (const start of order) {
    const b = byStart.get(start);
    newStart.set(start, cursor);
    for (let r = b.startRow; r <= b.endRow; r += 1) map.set(r, cursor + (r - b.startRow));
    cursor += b.endRow - b.startRow + 1;
  }
  const blockOf = (r) => blocks.find((b) => r >= b.startRow && r <= b.endRow) ?? null;
  const mapRow = (r) => map.get(r) ?? r;
  // A range inside one block moves with it; a range covering all processes, or
  // none of them, stays. Anything else cannot follow a reorder: left as is.
  const mapRange = (a, b) => {
    const lo = Math.min(a, b), hi = Math.max(a, b);
    if (hi < regionStart || lo > regionEnd) return [a, b];
    if (lo <= regionStart && hi >= regionEnd) return [a, b];
    const ba = blockOf(a);
    if (ba && ba === blockOf(b)) return [mapRow(a), mapRow(b)];
    return null;
  };
  const moved = blocks.filter((b) => newStart.get(b.startRow) !== b.startRow).length;
  return { map, newStart, regionStart, regionEnd, moved, mapRow, mapRange };
}

function copyValue(v) {
  if (v instanceof Date) return new Date(v.getTime());
  if (v && typeof v === 'object' && 'formula' in v) {
    return v.result instanceof Date ? { formula: v.formula } : { formula: v.formula, result: deepClone(v.result) };
  }
  return v && typeof v === 'object' ? deepClone(v) : v;
}

function permuteRows(ws, map) {
  const snaps = [];
  for (const [from, to] of map) {
    if (from === to) continue;
    const row = ws.getRow(from);
    const cells = [];
    row.eachCell({ includeEmpty: true }, (cell, c) => cells.push([c, copyValue(cell.value), deepClone(cell.style) ?? {}]));
    snaps.push({ to, height: row.height, hidden: row.hidden, outlineLevel: row.outlineLevel, cells });
  }
  // Every destination receives exactly one source row: clear it first.
  for (const s of snaps) {
    ws.getRow(s.to).eachCell({ includeEmpty: true }, (cell) => {
      cell.value = null;
      cell.style = {};
    });
  }
  for (const s of snaps) {
    const dest = ws.getRow(s.to);
    dest.height = s.height;
    dest.hidden = Boolean(s.hidden);
    dest.outlineLevel = s.outlineLevel ?? 0;
    for (const [c, value, style] of s.cells) {
      const cell = dest.getCell(c);
      cell.value = value;
      cell.style = style;
    }
    dest.commit();
  }
}

function mergesTouch(ws, lo, hi) {
  return Object.values(ws._merges ?? {}).some((m) => {
    const top = m.top ?? m.model?.top, bottom = m.bottom ?? m.model?.bottom;
    return top <= hi && bottom >= lo;
  });
}

export function applyMove(workbook, { plan, targets, log = () => {} }) {
  if (!plan.moved) return { blocksMoved: 0, formulasUpdated: 0, rangesLeft: 0 };
  const blocked = targets.find((ws) => mergesTouch(ws, plan.regionStart, plan.regionEnd));
  if (blocked) throw new Error(`"${blocked.name}" has merged cells among the process rows, so processes cannot be moved safely.`);

  expandSharedFormulas(workbook);
  let rangesLeft = 0;
  const mapRange = (a, b) => {
    const r = plan.mapRange(a, b);
    if (!r) rangesLeft += 1;
    return r;
  };
  const formulasUpdated = rewriteWorkbookFormulas(workbook, {
    affected: new Set(targets.map((ws) => normKey(ws.name))),
    mapRow: plan.mapRow,
    mapRange,
  });
  for (const ws of targets) permuteRows(ws, plan.map);
  log(`Moved ${plan.moved} process(es) in ${targets.length} sheet(s)`, 'success');
  if (rangesLeft) log(`${rangesLeft} formula range(s) span several processes and were left as they are`, 'warn');
  return { blocksMoved: plan.moved, formulasUpdated, rangesLeft };
}
