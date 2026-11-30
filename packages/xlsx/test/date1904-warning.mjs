import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import XLSX from '../src/index.cjs';

const require = createRequire(import.meta.url);
const { resetDate1900WarningForTests } = require('../src/internal/date1900-marks.cjs');

const warnings = [];
const originalWarn = console.warn;
console.warn = (...args) => warnings.push(args.join(' '));

function book(date1904, ws) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Data');
  if (date1904) wb.Workbook = { WBProps: { date1904: true } };
  return wb;
}

function writeAndCount(wb) {
  resetDate1900WarningForTests();
  warnings.length = 0;
  XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  return warnings.length;
}

const date = new Date(2024, 0, 15);
try {
  // Warns: 1904 workbook + Date converted to a 1900 serial.
  assert.equal(writeAndCount(book(true, XLSX.utils.aoa_to_sheet([[date]]))), 1);
  assert.match(warnings[0], /cellDates: true/);
  assert.match(warnings[0], /"Data"/);
  assert.equal(writeAndCount(book(true, XLSX.utils.json_to_sheet([{ d: date }]))), 1);
  const existing = XLSX.utils.aoa_to_sheet([['x']]);
  XLSX.utils.sheet_add_aoa(existing, [[date]], { origin: 'B1' });
  assert.equal(writeAndCount(book(true, existing)), 1);

  // No warning: cellDates, explicit date1904, 1900 workbook, or no Date at all.
  assert.equal(writeAndCount(book(true, XLSX.utils.aoa_to_sheet([[date]], { cellDates: true }))), 0);
  assert.equal(writeAndCount(book(true, XLSX.utils.aoa_to_sheet([[date]], { date1904: true }))), 0);
  assert.equal(writeAndCount(book(true, XLSX.utils.json_to_sheet([{ d: date }], { cellDates: true }))), 0);
  assert.equal(writeAndCount(book(false, XLSX.utils.aoa_to_sheet([[date]]))), 0);
  assert.equal(writeAndCount(book(true, XLSX.utils.aoa_to_sheet([[1, 'a']]))), 0);

  // Once per process: a second write does not warn again.
  resetDate1900WarningForTests();
  warnings.length = 0;
  const wb = book(true, XLSX.utils.aoa_to_sheet([[date]]));
  XLSX.write(wb, { type: 'buffer' });
  XLSX.write(wb, { type: 'buffer' });
  assert.equal(warnings.length, 1);

  // Output bytes are unchanged (SheetJS-compatible): the 1900 serial is written as-is.
  const ws = XLSX.utils.aoa_to_sheet([[date]], { UTC: false });
  const serial = ws.A1.v;
  const back = XLSX.read(XLSX.write(book(true, ws), { type: 'buffer' }), { type: 'buffer' });
  assert.equal(back.Sheets.Data.A1.v, serial);
} finally {
  console.warn = originalWarn;
}
console.log('date1904 Date-serial warning checks passed');
