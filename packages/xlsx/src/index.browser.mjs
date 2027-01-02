// Browser entry point — reached via the "browser" condition in package.json's `exports`
// map (see docs/xlsx-architecture.md's "Phase 2B-0: sync WASM/read() bridge feasibility").
// `read` and `write` differ from index.cjs because they must not use Node's `Buffer`, and
// the file functions because a browser has no filesystem. Every other export is the same
// implementation as index.cjs, re-exported below.
//
// The WASM module has two loaders with the same exports, both carrying the .wasm bytes as
// base64 and compiling them synchronously: elixcee_wasm.node.cjs (CommonJS, `Buffer`) and
// elixcee_wasm.browser.mjs (an ES module, `atob`). This file imports the second one. The
// shared modules reach the loader through internal/wasm-bridge.cjs, where package.json's
// `browser` map makes a bundler pick the same one, so a bundle holds the bytes once.
//
// index.cjs is a CommonJS module, so a browser needs a bundler.
import { readFormattedWorkbook, writeWorkbook } from './internal/wasm/elixcee_wasm.browser.mjs';
import { shapeWorkBook } from './internal/read-shape.cjs';
import { getTable } from './internal/ssf-adapter.cjs';

const ELIXCEE_UNSUPPORTED_READ_TYPE = 'ELIXCEE_UNSUPPORTED_READ_TYPE';

function toBytes(data, opts) {
  const o = opts || {};
  if (data instanceof Uint8Array) return data;
  // What `write(wb, { type: 'array' })` returns, and what a Worker receives.
  if (data instanceof ArrayBuffer) return new Uint8Array(data);
  if (Array.isArray(data)) return Uint8Array.from(data);
  if (typeof data === 'string' && o.type === 'base64') {
    const bin = atob(data);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; ++i) bytes[i] = bin.charCodeAt(i);
    return bytes;
  }
  const err = new Error(
    "read(): unsupported input — pass a Buffer/Uint8Array, or a base64 string with opts.type " +
      "=== 'base64'. Other xlsx@0.20.3 `type` values (binary/array/string/file) are not " +
      'implemented yet.'
  );
  err.code = ELIXCEE_UNSUPPORTED_READ_TYPE;
  throw err;
}

export function read(data, opts) {
  const bytes = toBytes(data, opts);
  return shapeWorkBook(JSON.parse(readFormattedWorkbook(bytes, getTable())), opts);
}

// readFile/readFileSync exist here purely so the browser entry's export SET stays identical
// to the Node entry's (checked by scripts/pack-consumer-smoke.mjs) — a missing export is a
// different, more confusing failure for a consumer than an explicit one. They throw
// unconditionally: there is no filesystem to read a path from in a browser, so there is no
// honest implementation, and silently returning an empty workbook or a rejected promise
// would both be worse than saying so. A consumer with bytes already in hand (a File/Blob
// read via FileReader, a fetch() response) should call read() with those bytes.
const ELIXCEE_UNSUPPORTED_IN_BROWSER = 'ELIXCEE_UNSUPPORTED_IN_BROWSER';

function readFileUnsupported() {
  const err = new Error(
    'readFile()/readFileSync() are unsupported in the browser build of @elixcee/xlsx: a ' +
      'browser has no filesystem to read a path from. Read the bytes yourself (FileReader, ' +
      'fetch, drag-and-drop) and pass them to read(bytes) instead.'
  );
  err.code = ELIXCEE_UNSUPPORTED_IN_BROWSER;
  throw err;
}

// Same two-names-one-function shape as the Node entry (and as the oracle itself), so the
// `readFile === readFileSync` identity holds in the browser build too.
export { readFileUnsupported as readFile, readFileUnsupported as readFileSync };

function writeFileUnsupported() {
  const err = new Error(
    'writeFile()/writeFileSync() are unsupported in the browser build of @elixcee/xlsx: a ' +
      'browser has no filesystem to write a path to. Call write(wb, {type: "buffer"|"array"|' +
      '"base64"}) instead and hand the bytes to a download/File-System-Access-API flow yourself.'
  );
  err.code = ELIXCEE_UNSUPPORTED_IN_BROWSER;
  throw err;
}

// Same two-names-one-function shape as writeFile/writeFileSync's Node counterpart.
export { writeFileUnsupported as writeFile, writeFileUnsupported as writeFileSync };

// `write` itself needs no filesystem. It differs from index.cjs's write() only in having
// no Node `Buffer`: type 'buffer' returns a plain Uint8Array. The bytes come from the same
// Rust writer, with the same validation, error codes and output types.
const ELIXCEE_UNSUPPORTED_BOOK_TYPE = 'ELIXCEE_UNSUPPORTED_BOOK_TYPE';
const ELIXCEE_UNSUPPORTED_WRITE_TYPE = 'ELIXCEE_UNSUPPORTED_WRITE_TYPE';

// Uint8Array -> base64 via btoa, chunked (a single String.fromCharCode(...bytes) spread
// blows the call stack on a large array — this package's own written files easily exceed
// that in a multi-sheet workbook). btoa/atob are the standard browser (and Node 16+) pair
// for this; toBytes() above already uses atob for the reverse direction, same rationale:
// no Buffer, since a real browser doesn't have one and esbuild's `platform: 'browser'`
// does not polyfill it (confirmed live — see zip-writer.cjs's own doc comment).
const BASE64_CHUNK = 0x8000;
function bytesToBase64(bytes) {
  let binary = '';
  for (let i = 0; i < bytes.length; i += BASE64_CHUNK) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + BASE64_CHUNK));
  }
  return btoa(binary);
}

export function write(wb, opts) {
  const o = opts || {};
  const bookType = o.bookType || 'xlsx';
  const hasVba = wb && (wb['!vbaProject'] instanceof Uint8Array || wb['!vbaProject'] instanceof ArrayBuffer);
  if (bookType !== 'xlsx' && bookType !== 'xlsm') {
    const err = new Error(
      `write(): bookType '${bookType}' is not supported — only 'xlsx' and 'xlsm' (with !vbaProject) are implemented ` +
        '(no ODS/CSV/TXT/legacy .xls output yet).'
    );
    err.code = ELIXCEE_UNSUPPORTED_BOOK_TYPE;
    throw err;
  }
  if (bookType === 'xlsm' && !hasVba) { const err = new Error("write(): bookType 'xlsm' requires workbook['!vbaProject'] bytes"); err.code = ELIXCEE_UNSUPPORTED_BOOK_TYPE; throw err; }
  if (bookType === 'xlsx' && hasVba) { const err = new Error("write(): workbook carries !vbaProject; use bookType 'xlsm'"); err.code = ELIXCEE_UNSUPPORTED_BOOK_TYPE; throw err; }
  const buf = writeWorkbook(wb);
  switch (o.type) {
    case 'buffer':
      return buf;
    case 'array':
      return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
    case 'base64':
      return bytesToBase64(buf);
    default: {
      const err = new Error(
        "write(): unsupported opts.type " +
          JSON.stringify(o.type) +
          " — pass 'buffer', 'array', or 'base64'. Other xlsx@0.20.3 `type` values " +
          "('binary'/'string'/'file') are not implemented yet."
      );
      err.code = ELIXCEE_UNSUPPORTED_WRITE_TYPE;
      throw err;
    }
  }
}

export {
  utils,
  SSF,
  encode_col,
  encode_row,
  encode_cell,
  encode_range,
  decode_col,
  decode_row,
  split_cell,
  decode_cell,
  decode_range,
  format_cell,
  sheet_new,
  sheet_add_aoa,
  sheet_add_json,
  sheet_add_dom,
  aoa_to_sheet,
  json_to_sheet,
  table_to_sheet,
  table_to_book,
  sheet_to_csv,
  sheet_to_txt,
  sheet_to_json,
  sheet_to_html,
  sheet_to_formulae,
  sheet_to_row_object_array,
  sheet_get_cell,
  book_new,
  book_append_sheet,
  book_set_sheet_visibility,
  cell_set_number_format,
  cell_set_hyperlink,
  cell_set_internal_link,
  cell_add_comment,
  sheet_set_array_formula,
  consts,
} from './index.cjs';
