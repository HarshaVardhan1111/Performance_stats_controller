// Keeps formulas pointing at the right cells after rows are inserted or moved.
// ExcelJS moves cells but never rewrites formula text, so we do it here.

import { normKey } from './text.js';

const SHEET_PREFIX = /^(?:'((?:[^']|'')+)'|([A-Za-z_À-￿][\w.À-￿]*))!/;
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)/;
const BLOCKED_BEFORE = /[\w.$'À-￿]/;
const BLOCKED_AFTER = /[\w(]/;

// Matches one cell reference at the start of a string, with an optional sheet.
function matchRef(text) {
  const sheetMatch = text.match(SHEET_PREFIX);
  const rest = sheetMatch ? text.slice(sheetMatch[0].length) : text;
  const cell = rest.match(CELL);
  if (!cell) return null;
  return {
    length: (sheetMatch ? sheetMatch[0].length : 0) + cell[0].length,
    prefix: sheetMatch ? sheetMatch[0] : '',
    sheet: sheetMatch ? (sheetMatch[1] ?? sheetMatch[2]).replace(/''/g, "'") : null,
    colAbs: cell[1],
    col: cell[2],
    rowAbs: cell[3],
    row: Number(cell[4]),
  };
}

const spell = (ref, row) => ref.prefix + ref.colAbs + ref.col + ref.rowAbs + row;

/**
 * Rewrite row numbers in a formula after rows moved in the sheets listed in
 * `affected` (a Set of normKey(sheetName)). `ownSheet` = the sheet the formula
 * lives in. `mapRow(r)` gives a cell's new row. `mapRange(a, b)` gives a range's
 * new [first, last] rows, or null to leave that range as it is.
 */
export function rewriteFormulaRows(formula, { ownSheet, affected, mapRow, mapRange = (a, b) => [mapRow(a), mapRow(b)] }) {
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];

    // Skip string literals ("" is an escaped quote).
    if (ch === '"') {
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === '"' && formula[j + 1] === '"') j += 2;
        else if (formula[j] === '"') break;
        else j += 1;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }

    const prev = i > 0 ? formula[i - 1] : '';
    const first = !prev || !BLOCKED_BEFORE.test(prev) ? matchRef(formula.slice(i)) : null;
    if (first && !BLOCKED_AFTER.test(formula[i + first.length] ?? '')) {
      const sheet = first.sheet ?? ownSheet;
      const moves = affected.has(normKey(sheet));
      // A range "A1:B2": the second half has no sheet of its own.
      let second = null;
      const colonAt = i + first.length;
      if (formula[colonAt] === ':') {
        const cand = matchRef(formula.slice(colonAt + 1));
        if (cand && !cand.prefix && !BLOCKED_AFTER.test(formula[colonAt + 1 + cand.length] ?? '')) second = cand;
      }
      if (second) {
        const rows = moves ? mapRange(first.row, second.row) : null;
        const [a, b] = rows ?? [first.row, second.row];
        out += `${spell(first, a)}:${spell(second, b)}`;
        i = colonAt + 1 + second.length;
      } else {
        out += spell(first, moves ? mapRow(first.row) : first.row);
        i += first.length;
      }
      continue;
    }

    out += ch;
    i += 1;
  }
  return out;
}

/** Row numbers after `count` rows were inserted above row `at`. */
export function shiftFormulaRows(formula, { at, count, ownSheet, affected }) {
  return rewriteFormulaRows(formula, { ownSheet, affected, mapRow: (r) => (r >= at ? r + count : r) });
}

/**
 * Turn shared formulas into normal ones. Shared formulas point at a "master"
 * cell by address, which breaks as soon as rows move.
 */
export function expandSharedFormulas(workbook) {
  workbook.eachSheet((ws) => {
    ws.eachRow({ includeEmpty: false }, (row) => {
      row.eachCell({ includeEmpty: false }, (cell) => {
        const v = cell.value;
        if (!v || typeof v !== 'object') return;
        if (v.sharedFormula) {
          const formula = cell.formula; // ExcelJS translates it from the master
          cell.value = formula ? { formula, result: v.result } : v.result ?? null;
        } else if (v.formula && (v.shareType || v.ref)) {
          cell.value = { formula: v.formula, result: v.result };
        }
      });
    });
  });
}

/** Rewrite every formula in the workbook with rewriteFormulaRows options. */
export function rewriteWorkbookFormulas(workbook, options) {
  let changed = 0;
  workbook.eachSheet((ws) => {
    ws.eachRow({ includeEmpty: false }, (row) => {
      row.eachCell({ includeEmpty: false }, (cell) => {
        const v = cell.value;
        if (!v || typeof v !== 'object' || typeof v.formula !== 'string') return;
        const formula = rewriteFormulaRows(v.formula, { ...options, ownSheet: ws.name });
        if (formula !== v.formula) {
          // Drop the cached result; Excel recalculates on open.
          cell.value = { formula };
          changed += 1;
        }
      });
    });
  });
  return changed;
}

/** Rewrite every formula in the workbook for an insert of `count` rows at `at`. */
export function shiftWorkbookFormulas(workbook, { at, count, affected }) {
  return rewriteWorkbookFormulas(workbook, { affected, mapRow: (r) => (r >= at ? r + count : r) });
}
