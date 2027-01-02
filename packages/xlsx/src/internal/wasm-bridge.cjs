'use strict';

// The one place that loads the Rust/WASM module (crates/elixcee-wasm, prebuilt and
// vendored under ./wasm because npm consumers have no Rust toolchain).
//
// It loads on first use, so a caller that only needs the plain-object helpers never
// pays for compiling it. In a browser bundle, package.json's `browser` map replaces
// the Node loader below with elixcee_wasm.browser.mjs, which has the same exports and
// needs neither `fs` nor `Buffer`.
let bridge;

function getWasmBridge() {
  return bridge || (bridge = require('./wasm/elixcee_wasm.node.cjs'));
}

module.exports = { getWasmBridge };
