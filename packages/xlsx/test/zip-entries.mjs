// Test helper: the entries of a ZIP archive, checked by Node's zlib, which is
// independent of the package's own writer.
import zlib from 'node:zlib';

export function zipEntries(bytes) {
  const buf = Buffer.from(bytes.buffer ?? bytes, bytes.byteOffset ?? 0, bytes.byteLength);
  const end = buf.length - 22;
  if (buf.readUInt32LE(end) !== 0x06054b50) throw new Error('missing ZIP end record');
  const entries = [];
  let at = buf.readUInt32LE(end + 16);
  for (let i = 0; i < buf.readUInt16LE(end + 10); ++i) {
    const nameLength = buf.readUInt16LE(at + 28);
    const name = buf.toString('utf8', at + 46, at + 46 + nameLength);
    const local = buf.readUInt32LE(at + 42);
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const packed = buf.subarray(start, start + buf.readUInt32LE(at + 20));
    const method = buf.readUInt16LE(at + 10);
    const data = method === 8 ? zlib.inflateRawSync(packed) : packed;
    if (data.length !== buf.readUInt32LE(at + 24)) throw new Error(`${name}: wrong size`);
    entries.push({ name, method, data, text: data.toString('utf8') });
    at += 46 + nameLength + buf.readUInt16LE(at + 30) + buf.readUInt16LE(at + 32);
  }
  return entries;
}
