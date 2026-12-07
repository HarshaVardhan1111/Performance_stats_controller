import { describe, it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import { makeStatsBook, roundTrip } from './__fixtures__/statsBook.js';
import { analyzeStats, applyChanges } from './pipeline.js';
import { parseEmployeeList, validateNewEmployee } from './employees.js';

const colA = (ws, from, to) => Array.from({ length: to - from + 1 }, (_, i) => ws.getCell(from + i, 1).value);

describe('analyzeStats', () => {
  it('finds template, process blocks, other rows and employees from the file only', () => {
    const a = analyzeStats(makeStatsBook());
    expect(a.ok).toBe(true);
    expect(a.layout.groups.map((g) => [g.kind, g.title, g.startRow, g.endRow])).toEqual([
      ['process', 'Alpha Trend', 2, 5],
      ['process', 'Beta Trend', 6, 8],
      ['other', 'Usage %', 9, 9],
      ['other', 'Leave A', 10, 11],
      ['other', 'Score', 12, 12],
    ]);
    expect(a.employees).toEqual([
      { id: '10000001', sheetName: 'Test User One' },
      { id: '10000002', sheetName: 'Test User Two' },
    ]);
    expect(a.otherSheets).toEqual(['Sheet1']);
    expect(a.targetCount).toBe(3);
    expect(a.noIdSheets).toEqual([]);
  });

  it('rejects a workbook without REF', () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Data');
    expect(analyzeStats(wb).ok).toBe(false);
  });
});

describe('insert rows anywhere, any number', () => {
  it('inserts in REF and every employee sheet, shifts formulas everywhere', async () => {
    const wb = makeStatsBook();
    const labels = ['Gamma Count', 'Average', 'Team Average', 'Internal Errors', 'Internal Quality %',
      'External Errors', 'External Quality %', 'Clarification', 'Oversight', 'Oversight %', 'Error Cost $', 'Extra', 'More'];
    const summary = applyChanges(wb, { inserts: [{ at: 6, labels, color: '#ABCDEF' }] });
    expect(summary.rowsAdded).toBe(13);

    const out = await roundTrip(wb);
    for (const name of ['REF', 'Test User One', 'Test User Two']) {
      const ws = out.getWorksheet(name);
      expect(colA(ws, 5, 7)).toEqual(['Error Cost $', 'Gamma Count', 'Average']);
      expect(ws.getCell(19, 1).value).toBe('Beta Trend');
      expect(ws.getCell(6, 1).fill.fgColor.argb).toBe('FFABCDEF');
      expect(ws.getCell(6, 1).font.bold).toBe(true);
    }
    const one = out.getWorksheet('Test User One');
    expect(one.getCell('B20').value).toBe(50);
    expect(one.getCell('C3').value.formula).toBe('B20/B22');
    expect(out.getWorksheet('Sheet1').getCell('A2').value.formula).toBe("'Test User One'!B20");
    expect(out.getWorksheet('Test User One').getCell('A1').value).toBe('10000001');
  });

  it('keeps the order of two blocks added at the same place', async () => {
    const wb = makeStatsBook();
    applyChanges(wb, {
      inserts: [
        { at: 9, labels: ['First'], color: '#FFFFFF' },
        { at: 9, labels: ['Second'], color: '#FFFFFF' },
        { at: 2, labels: ['Top'], color: '#FFFFFF' },
      ],
    });
    const ref = (await roundTrip(wb)).getWorksheet('REF');
    expect(ref.getCell(2, 1).value).toBe('Top');
    expect(colA(ref, 10, 12)).toEqual(['First', 'Second', 'Usage %']);
  });

  it('skips sheets whose rows do not match REF', () => {
    const wb = makeStatsBook();
    wb.getWorksheet('Test User Two').getCell('A4').value = 'Something else';
    const logs = [];
    const s = applyChanges(wb, { inserts: [{ at: 6, labels: ['New'], color: '#FFFFFF' }] }, { log: (m) => logs.push(m) });
    expect(s.sheetsSkipped).toEqual(['Test User Two']);
    expect(wb.getWorksheet('Test User Two').getCell(6, 1).value).toBe('Beta Trend');
    expect(logs.join(' ')).toMatch(/Test User Two/);
  });
});

describe('new employees', () => {
  it('copies REF (with inserted rows) and places the sheet after the last employee', async () => {
    const wb = makeStatsBook();
    const s = applyChanges(wb, {
      inserts: [{ at: 9, labels: ['New Row'], color: '#FFFFFF' }],
      employees: [{ id: '10000003', name: 'Test User  Three' }, { id: '10000001', name: 'Dup' }],
    });
    expect(s.sheetsCreated).toEqual([{ id: '10000003', name: 'Test User Three', sheetName: 'Test User Three' }]);
    expect(s.employeesSkipped[0].reason).toMatch(/already has sheet/);
    const out = await roundTrip(wb);
    expect(out.worksheets.map((w) => w.name)).toEqual(['REF', 'Test User One', 'Test User Two', 'Test User Three', 'Sheet1']);
    const ws = out.getWorksheet('Test User Three');
    expect(ws.getCell('A1').value).toBe('10000003');
    expect(ws.getCell(9, 1).value).toBe('New Row');
    expect(ws.getCell(2, 1).font.bold).toBe(true);
    expect(ws.getColumn(1).width).toBe(30);
  });

  it('validates manual entries', () => {
    const existing = [{ id: '10000001', sheetName: 'Test User One' }];
    expect(validateNewEmployee({ id: 'abc', name: 'X' }, { existing })).toMatch(/digits/);
    expect(validateNewEmployee({ id: '10000001', name: 'X' }, { existing })).toMatch(/Test User One/);
    expect(validateNewEmployee({ id: '10000009', name: '' }, { existing })).toMatch(/Name/);
    expect(validateNewEmployee({ id: '10000009', name: 'Ok' }, { existing })).toBeNull();
  });

  it('reads an employee list with headers or plain columns', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.addRows([['Emp ID', 'Name'], [10000005, 'Five'], [10000005, 'Five again'], ['', 'blank'], [10000006, 'Six']]);
    expect(parseEmployeeList(wb).employees).toEqual([{ id: '10000005', name: 'Five' }, { id: '10000006', name: 'Six' }]);

    const plain = new ExcelJS.Workbook();
    plain.addWorksheet('x').addRows([[10000007, 'Seven']]);
    expect(parseEmployeeList(plain).employees).toEqual([{ id: '10000007', name: 'Seven' }]);
  });
});

describe('stability', () => {
  it('also inserts into a sheet with the same rows but no Emp ID in A1', async () => {
    const wb = makeStatsBook();
    const noId = wb.addWorksheet('New Joiner');
    wb.getWorksheet('Test User One').eachRow((row, r) => {
      noId.getCell(r, 1).value = row.getCell(1).value;
    });
    noId.getCell('A1').value = null;
    const a = analyzeStats(wb);
    expect(a.noIdSheets).toEqual(['New Joiner']);
    expect(a.targetCount).toBe(4);
    applyChanges(wb, { inserts: [{ at: 6, labels: ['New'], color: '#FFFFFF' }] });
    const out = await roundTrip(wb);
    expect(out.getWorksheet('New Joiner').getCell(6, 1).value).toBe('New');
    expect(out.getWorksheet('Sheet1').getCell(6, 1).value).toBeNull();
  });

  it('prefers an "Emp ID" column over a serial "No" column in a list', () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('List').addRows([['No', 'Emp ID', 'Employee Name'], [1, 10000011, 'Eleven'], [2, 10000012, 'Twelve']]);
    expect(parseEmployeeList(wb).employees).toEqual([{ id: '10000011', name: 'Eleven' }, { id: '10000012', name: 'Twelve' }]);
  });

  it('makes safe, unique sheet names from odd names', async () => {
    const wb = makeStatsBook();
    const s = applyChanges(wb, {
      employees: [
        { id: '10000021', name: 'A/B: C*?[x]' },
        { id: '10000022', name: 'Test User One' },
        { id: '10000023', name: 'A very long employee name that goes past thirty one chars' },
      ],
    });
    const names = s.sheetsCreated.map((c) => c.sheetName);
    expect(names[0]).toBe('A B C x');
    expect(names[1]).toBe('Test User One (2)');
    expect(names[2].length).toBeLessThanOrEqual(31);
    const out = await roundTrip(wb);
    expect(out.getWorksheet('Test User One (2)').getCell('A1').value).toBe('10000022');
  });

  it('can apply twice in a row (second run builds on the first)', async () => {
    const once = await roundTrip(makeStatsBook());
    applyChanges(once, { inserts: [{ at: 9, labels: ['First run'], color: '#FFFFFF' }] });
    const twice = await roundTrip(once);
    const a = analyzeStats(twice);
    expect(a.layout.lastRow).toBe(13);
    applyChanges(twice, { inserts: [{ at: a.layout.lastRow + 1, labels: ['At the end'], color: '#FFFFFF' }] });
    const out = await roundTrip(twice);
    for (const name of ['REF', 'Test User One', 'Test User Two']) {
      expect(out.getWorksheet(name).getCell(9, 1).value).toBe('First run');
      expect(out.getWorksheet(name).getCell(14, 1).value).toBe('At the end');
    }
    expect(out.getWorksheet('Test User One').getCell('C3').value.formula).toBe('B7/B10');
  });
});

describe('move whole processes', () => {
  // Fixture: Alpha = rows 2-5, Beta = rows 6-8, then Usage %, Leave A, Leave B, Score.
  const ALPHA = 2, BETA = 6;

  it('swaps two processes in REF and every sheet; data, colour and formulas follow', async () => {
    const wb = makeStatsBook();
    const list = wb.getWorksheet('Sheet1');
    list.getCell('A3').value = { formula: "SUM('Test User One'!B2:B5)" }; // Alpha only
    list.getCell('A4').value = { formula: "SUM('Test User One'!B2:B8)" }; // all processes
    const s = applyChanges(wb, { order: [{ block: BETA }, { block: ALPHA }] });
    expect(s.blocksMoved).toBe(2);

    const out = await roundTrip(wb);
    for (const name of ['REF', 'Test User One', 'Test User Two']) {
      expect(colA(out.getWorksheet(name), 2, 9)).toEqual([
        'Beta Trend', 'Average orders', 'Error Cost $',
        'Alpha Trend', 'Average orders', 'Internal Errors', 'Error Cost $', 'Usage %',
      ]);
      expect(out.getWorksheet(name).getCell('A2').fill.fgColor.argb).toBe('FF93C47D');
    }
    const one = out.getWorksheet('Test User One');
    expect(one.getCell('B3').value).toBe(50); // Beta "Average orders" moved from row 7 to 3
    expect(one.getCell('C6').value.formula).toBe('B3/B9'); // the cell moved 3 -> 6, B7 -> B3
    expect(one.getCell('A1').value).toBe('10000001');
    const sheet1 = out.getWorksheet('Sheet1');
    expect(sheet1.getCell('A2').value.formula).toBe("'Test User One'!B3");
    expect(sheet1.getCell('A3').value.formula).toBe("SUM('Test User One'!B5:B8)");
    expect(sheet1.getCell('A4').value.formula).toBe("SUM('Test User One'!B2:B8)");
  });

  it('does nothing when the order is unchanged', () => {
    const wb = makeStatsBook();
    expect(applyChanges(wb, { order: [{ block: ALPHA }, { block: BETA }] }).blocksMoved).toBe(0);
  });

  it('places a new process between moved ones, and keeps a row insert inside its process', async () => {
    const wb = makeStatsBook();
    applyChanges(wb, {
      inserts: [
        { at: 7, labels: ['Inside Beta'], color: '#FFFFFF' },
        { at: ALPHA, labels: ['Gamma Trend', 'Error Cost $'], color: '#ABCDEF' },
      ],
      order: [{ block: BETA }, { insert: 1 }, { block: ALPHA }],
    });
    const ref = (await roundTrip(wb)).getWorksheet('REF');
    expect(colA(ref, 2, 12)).toEqual([
      'Beta Trend', 'Inside Beta', 'Average orders', 'Error Cost $',
      'Gamma Trend', 'Error Cost $',
      'Alpha Trend', 'Average orders', 'Internal Errors', 'Error Cost $', 'Usage %',
    ]);
    expect(ref.getCell('A6').fill.fgColor.argb).toBe('FFABCDEF');
  });

  it('puts a new process at the end of the processes, above the summary rows', async () => {
    const wb = makeStatsBook();
    applyChanges(wb, {
      inserts: [{ at: 9, labels: ['Last Trend'], color: '#FFFFFF' }],
      order: [{ block: BETA }, { block: ALPHA }, { insert: 0 }],
    });
    const ref = (await roundTrip(wb)).getWorksheet('REF');
    expect(colA(ref, 8, 10)).toEqual(['Error Cost $', 'Last Trend', 'Usage %']);
  });

  it('refuses an order that drops or repeats a process', () => {
    expect(() => applyChanges(makeStatsBook(), { order: [{ block: BETA }] })).toThrow(/every process/);
    expect(() => applyChanges(makeStatsBook(), { order: [{ block: BETA }, { block: BETA }] })).toThrow(/every process/);
  });
});
