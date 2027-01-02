// The structure of written files, where Excel's schema is stricter than this package's own
// reader: element order, attribute separators and reserved style slots.
import assert from 'node:assert/strict';
import * as node from '../src/index.mjs';
import * as browser from '../src/index.browser.mjs';
import { zipEntries } from './zip-entries.mjs';

const sheet = node.aoa_to_sheet([['a', 1], ['b', 2]]);
sheet['!cols'] = [{ wch: 10 }, { wch: 20 }, { hidden: true }];
sheet['!conditionalFormats'] = [
  { sqref: 'B1:B2', type: 'cellIs', operator: 'greaterThan', formula: '1', stopIfTrue: true, dxf: { fill: { fgColor: { rgb: 'FF0000' } } } },
];
sheet['!dataValidations'] = [{ type: 'list', sqref: 'A1', formula1: '"a,b"' }];
sheet.A1.s = { font: { bold: true }, fill: { fgColor: { rgb: '00FF00' } } };
const workbook = { SheetNames: ['S'], Sheets: { S: sheet } };

const entries = zipEntries(node.write(workbook, { type: 'buffer' }));
const text = (name) => entries.find((entry) => entry.name === name).text;
const inOrder = (xml, tags) => {
  const found = tags.map((tag) => xml.indexOf(`<${tag}`));
  assert.ok(!found.includes(-1), `missing one of ${tags}`);
  assert.deepEqual(found, [...found].sort((a, b) => a - b), `wrong order of ${tags}`);
};

const xml = text('xl/worksheets/sheet1.xml');
inOrder(xml, ['dimension', 'cols', 'sheetData', 'conditionalFormatting', 'dataValidations']);
assert.match(xml, /<cols>(<col [^<>]*\/>){3}<\/cols>/);
assert.match(xml, /<cfRule type="cellIs" priority="1" dxfId="0" stopIfTrue="1" operator="greaterThan">/);

const styles = text('xl/styles.xml');
inOrder(styles, ['fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles']);
// Excel draws fills 0 and 1 as `none` and `gray125` whatever the file says.
assert.match(styles, /<fills count="3"><fill><patternFill patternType="none"\/><\/fill><fill><patternFill patternType="gray125"\/><\/fill>/);
assert.match(styles, /<xf numFmtId="0" fontId="1" fillId="2"/);
assert.match(styles, /<dxf><fill>.*<bgColor rgb="FFFF0000"\/>/);

// Both entry points write the same compressed bytes, every time.
const again = browser.write(workbook, { type: 'buffer' });
assert.deepEqual(Buffer.from(again), node.write(workbook, { type: 'buffer' }));
assert.ok(entries.some((entry) => entry.method === 8));

// An invalid number format leaves the cell without text instead of failing the read.
const broken = { SheetNames: ['S'], Sheets: { S: { '!ref': 'A1:B1', A1: { t: 'n', v: 1, z: '["' }, B1: { t: 'n', v: 0.5, z: '0%' } } } };
const cells = node.read(node.write(broken, { type: 'buffer' })).Sheets.S;
assert.equal(cells.A1.w, undefined);
assert.equal(cells.B1.w, '50%');

// SSF's table can be extended, and read() and format() both see it.
const id = node.SSF.load('0.000');
assert.equal(node.SSF.load('0.000'), id);
assert.equal(node.SSF.get_table()[id], '0.000');
assert.equal(node.SSF.format(id, 1.5), '1.500');
assert.equal(node.SSF.is_date('yyyy-mm-dd'), true);
assert.equal(node.SSF.is_date(14), false);
assert.equal(node.SSF.parse_date_code(44197.5).y, 2021);

console.log('written parts and number formats passed');
