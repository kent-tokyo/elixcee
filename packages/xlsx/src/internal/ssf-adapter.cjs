'use strict';

// Number formatting: a thin facade over the Rust formatter in
// crates/elixcee-wasm/src/ssf.rs, a port of SheetJS's SSF (see docs/licensing.md).
// compat/differential/ssf-format.test.mjs compares it with the engine bundled in
// xlsx@0.20.3.
const { getWasmBridge } = require('./wasm-bridge.cjs');

// SSF lets callers change the built-in format table, so the table is a plain object
// that this module owns and passes to Rust.
const TABLE_SIZE = 0x188;
let table;

function getTable() {
  return table || (table = getWasmBridge().ssfTable());
}

function format(fmt, v, opts) {
  return getWasmBridge().ssfFormat(fmt, v, opts, getTable());
}

// `format` for a list of values. Numbers (the usual case) cross into WASM once;
// any other list is formatted one value at a time.
function formatBatch(fmt, values, opts) {
  const list = Array.from(values);
  if (!list.every((v) => typeof v === 'number')) return list.map((v) => format(fmt, v, opts));
  return JSON.parse(getWasmBridge().ssfFormatNumbers(fmt, Float64Array.from(list), opts, getTable()));
}

function load(fmt, idx) {
  const formats = getTable();
  let id = typeof idx === 'number' ? idx : +idx || -1;
  if (typeof idx !== 'number') {
    // Reuse the slot that already has this format, else take the first free one.
    for (let i = 0; i < TABLE_SIZE; ++i) {
      if (formats[i] === undefined) {
        if (id < 0) id = i;
      } else if (formats[i] === fmt) {
        id = i;
        break;
      }
    }
    if (id < 0) id = TABLE_SIZE - 1;
  }
  formats[id] = fmt;
  return id;
}

// The public SheetJS-compatible namespace.
const SSF = {
  version: '0.11.2',
  format,
  formatBatch,
  is_date: (fmt) => typeof fmt === 'string' && getWasmBridge().ssfIsDate(fmt),
  parse_date_code: (v, opts, b2) => getWasmBridge().ssfParseDateCode(+v, opts, !!b2),
  load,
  load_table(formats) {
    for (let i = 0; i < TABLE_SIZE; ++i) if (formats[i] !== undefined) load(formats[i], i);
  },
  get_table: getTable,
  get _table() {
    return getTable();
  },
};

module.exports = { format, getTable, SSF };
