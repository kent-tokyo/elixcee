import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import XLSX from '../src/index.cjs';

const dir = mkdtempSync(join(tmpdir(), 'elixcee-date1904-'));
const python = process.env.PYTHON || 'python3';
try {
  for (const date1904 of [false, true]) {
    const source = join(dir, `source-${date1904}.xlsx`);
    execFileSync(python, ['-c', `
import datetime, sys
from openpyxl import Workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904
w = Workbook()
if sys.argv[2] == 'true': w.epoch = CALENDAR_MAC_1904
w.active['A1'] = datetime.datetime(2024, 1, 15)
w.save(sys.argv[1])
`, source, String(date1904)]);

    for (const cellDates of [false, true]) {
      const wb = XLSX.read(readFileSync(source), { type: 'buffer', cellNF: true, cellDates });
      assert.equal(!!wb.Workbook?.WBProps?.date1904, date1904);
      wb.Sheets[wb.SheetNames[0]].B1 = { t: 'd', v: new Date('2024-01-15T00:00:00Z') };
      wb.Sheets[wb.SheetNames[0]]['!ref'] = 'A1:B1';
      const output = join(dir, `output-${date1904}-${cellDates}.xlsx`);
      XLSX.writeFile(wb, output);
      const result = execFileSync(python, ['-c', `
import json, sys, zipfile
from openpyxl import load_workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904
p = sys.argv[1]
w = load_workbook(p)
with zipfile.ZipFile(p) as z:
 print(json.dumps({'epoch': w.epoch == CALENDAR_MAC_1904, 'values': [w.active[c].value.isoformat() for c in ('A1','B1')], 'workbook': z.read('xl/workbook.xml').decode(), 'sheet': z.read('xl/worksheets/sheet1.xml').decode()}))
`, output], { encoding: 'utf8' });
      const actual = JSON.parse(result);
      assert.equal(actual.epoch, date1904);
      assert.deepEqual(actual.values, ['2024-01-15T00:00:00', '2024-01-15T00:00:00']);
      assert.equal(actual.workbook.includes('date1904="1"'), date1904);
      const serial = date1904 ? 43844 : 45306;
      assert.equal((actual.sheet.match(new RegExp(`<v>${serial}</v>`, 'g')) || []).length, 2);
    }
  }
  console.log('1900/1904 date round trips passed');
} finally {
  rmSync(dir, { recursive: true, force: true });
}
