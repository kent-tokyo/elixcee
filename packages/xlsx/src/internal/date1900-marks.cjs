'use strict';

// Worksheets that received a JavaScript Date converted to a 1900-system serial
// (sheet_add_aoa / sheet_add_json / table_to_sheet without opts.cellDates, and for
// sheet_add_aoa also without opts.date1904). That conversion matches xlsx@0.20.3, but
// such a sheet written into a date1904 workbook shows every date ~4 years (1462 days)
// later. write()/writeFile() warns once per process when that combination occurs; the
// output bytes are unchanged (SheetJS-compatible). A WeakSet keeps the marker off the
// worksheet object itself, so no enumerable key or `!`-prefixed property is added.
const marked = new WeakSet();
let warned = false;

function markDate1900Serial(ws) {
  if (ws && typeof ws === 'object') marked.add(ws);
}

function warnDate1900SerialsIn1904(wb) {
  if (warned || !wb || !wb.Workbook || !wb.Workbook.WBProps || !wb.Workbook.WBProps.date1904) return;
  const names = Array.isArray(wb.SheetNames) ? wb.SheetNames : [];
  const hit = names.find((name) => wb.Sheets && marked.has(wb.Sheets[name]));
  if (hit === undefined) return;
  warned = true;
  if (typeof console !== 'undefined' && typeof console.warn === 'function') {
    console.warn(
      `@elixcee/xlsx: sheet "${hit}" has Date values converted to 1900-system serials, but the ` +
        'workbook uses the 1904 date system (Workbook.WBProps.date1904), so those dates will be ' +
        'saved ~4 years later. Pass { cellDates: true } (or, for sheet_add_aoa, { date1904: true }) ' +
        'when adding Dates. This matches xlsx@0.20.3 behavior; the file is written unchanged.'
    );
  }
}

function resetDate1900WarningForTests() {
  warned = false;
}

module.exports = { markDate1900Serial, warnDate1900SerialsIn1904, resetDate1900WarningForTests };
