import assert from 'node:assert/strict';
import { inspectZipBudget } from '../src/zip-budget.js';

const bytes = (text) => new TextEncoder().encode(text);

// inspectZipBudget() reads only the names and sizes, so CRCs stay zero.
function makeZip(entries) {
  const parts = [];
  const central = [];
  let offset = 0;
  for (const { name, data } of entries) {
    const fields = Buffer.alloc(26);
    fields.writeUInt16LE(20, 0);
    fields.writeUInt32LE(data.length, 14);
    fields.writeUInt32LE(data.length, 18);
    fields.writeUInt16LE(name.length, 22);
    const tail = Buffer.alloc(14);
    tail.writeUInt32LE(offset, 10);
    const local = Buffer.concat([Buffer.from('PK\x03\x04'), fields, Buffer.from(name), data]);
    central.push(Buffer.from('PK\x01\x02\x14\0'), fields, tail, Buffer.from(name));
    parts.push(local);
    offset += local.length;
  }
  const directory = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.write('PK\x05\x06', 'latin1');
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...parts, directory, end]));
}
const safe = inspectZipBudget(makeZip([{ name: 'xl/workbook.xml', data: bytes('<workbook/>') }]));
assert.equal(safe.hasExternalLinks, false);

const external = inspectZipBudget(makeZip([
  { name: 'xl/workbook.xml', data: bytes('<workbook/>') },
  { name: 'xl/externalLinks/externalLink1.xml', data: bytes('<externalLink/>') },
]));
assert.equal(external.hasExternalLinks, true);
const unsupported = inspectZipBudget(makeZip([
  { name: 'xl/workbook.xml', data: bytes('<workbook/>') },
  { name: 'xl/pivotCache/pivotCacheDefinition1.xml', data: bytes('<pivotCacheDefinition/>') },
  { name: 'xl/media/image1.png', data: bytes('image') },
]));
assert.deepEqual(unsupported.unsupportedParts, ['media', 'pivotCache']);
console.log('zip budget external-link detection passed');
