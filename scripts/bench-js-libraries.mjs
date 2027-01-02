// Read and write the same 200,000-cell workbook with @elixcee/xlsx, SheetJS and
// ExcelJS. Each measurement runs in its own process; the median of five is printed.
//
//   (cd compat && npm ci)
//   npm install --prefix /tmp/bench-exceljs exceljs@4
//   EXCELJS=/tmp/bench-exceljs/node_modules/exceljs node scripts/bench-js-libraries.mjs
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const ROWS = 10_000;
const COLS = 20;
const libraries = {
  '@elixcee/xlsx': path.join(ROOT, 'packages/xlsx/src/index.cjs'),
  SheetJS: path.join(ROOT, 'compat/node_modules/xlsx'),
  ExcelJS: process.env.EXCELJS || 'exceljs',
};

const value = (r, c) => (c % 2 ? `item ${r % 500}` : r * c + 0.25);
const rows = () => Array.from({ length: ROWS }, (_, r) => Array.from({ length: COLS }, (_, c) => value(r, c)));

async function write(name, file) {
  const lib = require(libraries[name]);
  const data = rows();
  const start = performance.now();
  if (name === 'ExcelJS') {
    const wb = new lib.Workbook();
    wb.addWorksheet('S').addRows(data);
    await wb.xlsx.writeFile(file);
  } else {
    const wb = lib.utils.book_new();
    lib.utils.book_append_sheet(wb, lib.utils.aoa_to_sheet(data), 'S');
    // SheetJS stores uncompressed unless asked; compare compressed files.
    fs.writeFileSync(file, lib.write(wb, { type: 'buffer', bookType: 'xlsx', compression: true }));
  }
  return performance.now() - start;
}

async function read(name, file) {
  const lib = require(libraries[name]);
  const bytes = fs.readFileSync(file);
  const start = performance.now();
  let last;
  if (name === 'ExcelJS') {
    const wb = new lib.Workbook();
    await wb.xlsx.load(bytes);
    last = wb.getWorksheet(1).getCell(ROWS, COLS).value;
  } else {
    const wb = lib.read(bytes);
    const ws = wb.Sheets[wb.SheetNames[0]];
    last = ws[lib.utils.encode_cell({ r: ROWS - 1, c: COLS - 1 })].v;
  }
  const ms = performance.now() - start;
  if (last !== value(ROWS - 1, COLS - 1)) throw new Error(`${name} read ${last}`);
  return ms;
}

if (process.argv[2]) {
  const [, , op, name, file] = process.argv;
  console.log(await (op === 'write' ? write : read)(name, file));
} else {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'bench-js-'));
  const run = (op, name, file) =>
    [...Array(5)]
      .map(() => Number(execFileSync(process.execPath, [fileURLToPath(import.meta.url), op, name, file])))
      .sort((a, b) => a - b)[2];
  const source = path.join(dir, 'source.xlsx');
  execFileSync(process.execPath, [fileURLToPath(import.meta.url), 'write', 'SheetJS', source]);
  console.log(`| Library | read, ms | write, ms | written file, KiB |\n|---|---:|---:|---:|`);
  for (const name of Object.keys(libraries)) {
    const out = path.join(dir, `${name.replace(/\W/g, '')}.xlsx`);
    const w = run('write', name, out);
    const r = run('read', name, source);
    console.log(`| ${name} | ${r.toFixed(0)} | ${w.toFixed(0)} | ${(fs.statSync(out).size / 1024).toFixed(0)} |`);
  }
  fs.rmSync(dir, { recursive: true });
}
