// JavaScript XLSX benchmark worker, same workload and CLI as
// compat/benchmarks/rust-native:
//   node bench.mjs <op> <library> <rows> <repeat> <input.xlsx> <out-dir>
// One untimed warm-up run first (in the libraries' favour). Readers must
// return every input value; written files are checked by the Rust worker's
// verify-file command (run.py does that).
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const ExcelJS = require('exceljs');
const SheetJS = require('xlsx');

const COLUMNS = 10;
function cell(row, col) {
  if (row === 0) return `h${col}`;
  const r = row - 1;
  switch (col % 3) {
    case 0: return r * COLUMNS + col;
    case 1: return (r + col) / 8;
    default: return `s${r % 1000}-${col}`;
  }
}
function row(r) { const out = new Array(COLUMNS); for (let c = 0; c < COLUMNS; c++) out[c] = cell(r, c); return out; }

class Digest {
  constructor() { this.cells = 0; this.sum = 0; this.bytes = 0; }
  add(v) {
    if (v === null || v === undefined || v === '') return;
    this.cells++;
    if (typeof v === 'number') this.sum += v; else if (typeof v === 'string') this.bytes += v.length;
    else throw new Error(`unexpected value ${v}`);
  }
  same(o) { return this.cells === o.cells && this.sum === o.sum && this.bytes === o.bytes; }
}
function expected(rows) { const d = new Digest(); for (let r = 0; r <= rows; r++) for (const v of row(r)) d.add(v); return d; }

async function run(op, lib, rows, input, out) {
  switch (`${op}/${lib}`) {
    case 'write/exceljs-stream': {
      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: out, useSharedStrings: true });
      const ws = wb.addWorksheet('Sheet1');
      for (let r = 0; r <= rows; r++) ws.addRow(row(r)).commit();
      ws.commit();
      await wb.commit();
      return null;
    }
    case 'write/exceljs': {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      for (let r = 0; r <= rows; r++) ws.addRow(row(r));
      await wb.xlsx.writeFile(out);
      return null;
    }
    case 'write/sheetjs': {
      const aoa = []; for (let r = 0; r <= rows; r++) aoa.push(row(r));
      const wb = SheetJS.utils.book_new();
      SheetJS.utils.book_append_sheet(wb, SheetJS.utils.aoa_to_sheet(aoa), 'Sheet1');
      SheetJS.writeFile(wb, out, { compression: true });
      return null;
    }
    case 'read/sheetjs': {
      const wb = SheetJS.readFile(input, { dense: true });
      const d = new Digest();
      for (const r of SheetJS.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true })) for (const v of r) d.add(v);
      return d;
    }
    case 'read/elixcee-xlsx': {
      const X = (await import('@elixcee/xlsx')).default ?? (await import('@elixcee/xlsx'));
      const wb = X.readFile(input, { dense: true });
      const d = new Digest();
      for (const r of X.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true })) for (const v of r) d.add(v);
      return d;
    }
    case 'read/exceljs-stream': {
      const d = new Digest();
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(input, { sharedStrings: 'cache', worksheets: 'emit' });
      for await (const ws of reader) for await (const r of ws) for (const v of r.values) d.add(v);
      return d;
    }
    case 'read/exceljs': {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(input);
      const d = new Digest();
      wb.worksheets[0].eachRow((r) => { for (const v of r.values) d.add(v); });
      return d;
    }
    default: throw new Error(`unknown ${op}/${lib}`);
  }
}

const [op, lib, rowsArg, repeatArg, input, outDir] = process.argv.slice(2);
const rows = Number(rowsArg), repeat = Number(repeatArg);
const out = path.join(outDir, `${op}-${lib}-${rows}.xlsx`);
const want = expected(rows);
const check = (got) => { if (got && !got.same(want)) throw new Error(`${lib} read ${JSON.stringify(got)} want ${JSON.stringify(want)}`); };
fs.rmSync(out, { force: true });
check(await run(op, lib, rows, input, out)); // warm-up
const samples = [];
for (let i = 0; i < repeat; i++) {
  fs.rmSync(out, { force: true });
  globalThis.gc?.();
  const start = process.hrtime.bigint();
  const got = await run(op, lib, rows, input, out);
  samples.push(Number(process.hrtime.bigint() - start) / 1e9);
  check(got);
}
const size = fs.existsSync(out) ? fs.statSync(out).size : 0;
console.log(JSON.stringify({ op, library: lib, rows, cells: (rows + 1) * COLUMNS, samples_s: samples, output_bytes: size, output: out }));
