// Type shapes mirror the covered subset of xlsx@0.20.3's own types/index.d.ts (CellAddress, Range, Origin/AOA/
// JSON/CSV option interfaces) so existing `xlsx`-typed consumer code keeps compiling
// unchanged. Phase 1B-1 added worksheet mutation (sheet_add_aoa/sheet_add_json) and a
// number-format subset (format_cell/cell_set_number_format, now full — Phase 1B-2B).
// Phase 1B-2A added formula extraction (sheet_to_formulae) and cell metadata (hyperlink/
// comment/array formula). Phase 1B-2B adds text export (sheet_to_csv/sheet_to_txt) — see
// docs/xlsx-architecture.md's Phase 1B plan for what's next.

export interface CellAddress {
  c: number;
  r: number;
}

export interface Range {
  s: CellAddress;
  e: CellAddress;
}

export interface CellObject {
  v?: string | number | boolean | Date;
  t: 'b' | 'n' | 'e' | 's' | 'd' | 'z';
  f?: string;
  [key: string]: unknown;
}

export interface BasicChartProjection {
  type?: 'bar' | 'line';
  title?: string;
  xAxisTitle?: string;
  yAxisTitle?: string;
  ref: string;
  legend?: boolean;
  widthCols?: number;
  heightRows?: number;
}

export interface DataValidationProjection {
  type: string;
  sqref: string[];
  operator?: string;
  formula1?: string;
  formula2?: string;
  allowBlank?: boolean;
  showInputMessage?: boolean;
  showErrorMessage?: boolean;
  errorTitle?: string;
  error?: string;
}
export interface ConditionalFormatProjection {
  type?: 'cellIs' | 'expression';
  sqref: string[];
  operator?: 'equal' | 'notEqual' | 'lessThan' | 'lessThanOrEqual' | 'greaterThan' | 'greaterThanOrEqual' | 'between' | 'notBetween';
  formula: string;
  formula2?: string;
  priority?: number;
  stopIfTrue?: boolean;
  dxf?: { font?: { bold?: boolean; italic?: boolean; underline?: boolean; color?: { rgb?: string } }; fill?: { fgColor?: { rgb?: string }; fg?: { rgb?: string }; color?: { rgb?: string } } };
}
export interface TableProjection {
  name?: string;
  displayName?: string;
  ref: string;
  autoFilterRef?: string;
  autoFilterColumns?: Array<{ colId: number; hiddenButton?: boolean; showButton?: boolean; criteria: { kind: 'values'; values: string[] } | { kind: 'blank' } | { kind: 'custom'; op1: string; val1: string; and?: boolean; op2?: string; val2?: string } | { kind: 'top10'; top?: boolean; percent?: boolean; val: number } }>;
  columns?: Array<{ name: string }>;
  styleName?: string;
}
export interface RowInfo {
  hidden?: boolean;
  /** Row height in points (1..409). */
  hpt?: number;
}
export interface ColumnInfo {
  hidden?: boolean;
  /** Column width in character units (0.5..255). */
  wch?: number;
}
export type WorkSheet = { [address: string]: CellObject | unknown } & {
  '!data'?: CellObject[][];
  '!ref'?: string;
  '!merges'?: Range[];
  '!rows'?: Array<RowInfo | undefined>;
  '!cols'?: Array<ColumnInfo | undefined>;
  '!dataValidations'?: DataValidationProjection[];
  '!conditionalFormats'?: ConditionalFormatProjection[];
  '!tables'?: TableProjection[];
  '!charts'?: BasicChartProjection[];
  '!comments'?: Array<{ ref: string; author?: string; text?: string }>;
};

export interface WorkBook {
  SheetNames: string[];
  Sheets: { [name: string]: WorkSheet };
  Workbook?: { WBProps?: { date1904?: boolean }; Sheets?: Array<{ Hidden?: 0 | 1 | 2 }>; Names?: Array<{ Name: string; Ref: string; Sheet?: number; Hidden?: boolean }> };
  /** Opaque XLSM VBA project bytes. The browser preserves them but never executes them. */
  '!vbaProject'?: Uint8Array | ArrayBuffer;
}

// The oracle's own types/index.d.ts declares this field as `SHEET_VERYHIDDEN` (no
// underscore before "HIDDEN"), but its REAL RUNTIME object's own key is
// `SHEET_VERY_HIDDEN` (confirmed live via Object.getOwnPropertyDescriptor, not assumed
// from the types file) — a genuine mismatch already present in the oracle itself between
// its shipped types and its shipped runtime. Declared here as SHEET_VERY_HIDDEN,
// matching this package's actual runtime `consts` object (packages/xlsx/src/index.cjs) —
// typing it as SHEET_VERYHIDDEN would type-check but read `undefined` at runtime, which
// is worse than the gap it would be closing. See docs/typescript-compatibility.md — this
// is the one deliberate INCOMPATIBLE entry in the classification scheme, chosen over
// EXACT specifically because mirroring the oracle's admittedly-buggy types here would
// make elixcee's own types describe elixcee's own runtime incorrectly.
export interface XLSXConsts {
  SHEET_VISIBLE: 0;
  SHEET_HIDDEN: 1;
  SHEET_VERY_HIDDEN: 2;
}

export interface OriginOption {
  /** Top-Left cell for the operation (CellAddress, "A1"-style string, or row number) */
  origin?: number | string | CellAddress;
}

export interface AOA2SheetOpts {
  dense?: boolean;
  sheetStubs?: boolean;
  cellDates?: boolean;
  nullError?: boolean;
  /** Use specified date format */
  dateNF?: string | number;
}

export interface SheetAOAOpts extends AOA2SheetOpts, OriginOption {}

export interface JSON2SheetOpts {
  /** Use specified column order */
  header?: string[];
  /** Skip header row in generated sheet */
  skipHeader?: boolean;
  cellDates?: boolean;
  nullError?: boolean;
  dateNF?: string | number;
}

export interface SheetJSONOpts extends JSON2SheetOpts, OriginOption {}

export interface Sheet2CSVOpts {
  /** Field Separator ("delimiter") */
  FS?: string;
  /** Record Separator ("row separator") */
  RS?: string;
  /** Remove trailing field separators in each record */
  strip?: boolean;
  /** Include blank lines in the CSV output */
  blankrows?: boolean;
  /** Skip hidden rows and columns in the CSV output */
  skipHidden?: boolean;
  /** Force quotes around fields */
  forceQuotes?: boolean;
  /** if true, return raw numbers; if false, return formatted numbers */
  rawNumbers?: boolean;
  dateNF?: string | number;
}

export interface Sheet2TXTOpts extends Sheet2CSVOpts {
  /** Retained for SheetJS call compatibility; text output is a plain string */
  type?: 'string';
}

export interface Sheet2JSONOpts {
  /** Output format: 1 -> 0-based index-number keys, "A" -> column-letter keys, an
   * array -> explicit header names, omitted -> infer from row 0's formatted text */
  header?: 'A' | 1 | string[];
  /** Override worksheet range */
  range?: any;
  /** Include or omit blank lines in the output */
  blankrows?: boolean;
  /** Default value for null/undefined values */
  defval?: any;
  /** if true, return raw data; if false, return formatted text */
  raw?: boolean;
  /** if true, skip hidden rows and columns */
  skipHidden?: boolean;
  /** if true, return raw numbers; if false, return formatted numbers */
  rawNumbers?: boolean;
  dateNF?: string | number;
}

// Field name overlaps with Sheet2JSONOpts.header, but the meaning is unrelated (matches
// the oracle's own two separate interfaces): here header/footer are the HTML document
// prefix/suffix strings (default HTML_BEGIN/HTML_END), not a JSON key-derivation mode.
export interface Sheet2HTMLOpts {
  /** TABLE element id attribute */
  id?: string;
  /** Add contenteditable to every cell */
  editable?: boolean;
  /** Header HTML */
  header?: string;
  /** Footer HTML */
  footer?: string;
  /** Preserve cell.h as raw HTML; default false for untrusted input safety */
  rawHtml?: boolean;
}

// Buffer-first read — see packages/xlsx/src/index.cjs's `read` doc comment for exactly
// what's supported: Buffer/Uint8Array/ArrayBuffer, or a base64 string with opts.type === 'base64';
// formulas and merges always; hidden-row/col mapping with opts.cellStyles; formatted
// `.w` text always; resolved format-code `.z` with opts.cellNF (opts.cellStyles implies
// it); date-typed cells (`t:'d'`) with opts.cellDates. `opts` is typed narrowly, not the
// oracle's own ParsingOptions, since only these fields have any effect here — declaring
// the rest would silently promise options this reader does not implement.
export function read(
  data: Uint8Array | ArrayBuffer | number[] | string,
  opts?: { type?: 'base64'; cellStyles?: boolean; cellNF?: boolean; cellDates?: boolean }
): WorkBook;

// Node-only file-path entry points. Declared with the oracle's own two-names-one-function
// shape (`XLSX.readFile === XLSX.readFileSync`, confirmed live). The BROWSER build exports
// both names too, but they throw `ELIXCEE_UNSUPPORTED_IN_BROWSER` — there is no filesystem
// to read from there. Same narrow opts as `read` above, for the same reason.
export function readFile(
  filename: string,
  opts?: { cellStyles?: boolean; cellNF?: boolean; cellDates?: boolean }
): WorkBook;
export function readFileSync(
  filename: string,
  opts?: { cellStyles?: boolean; cellNF?: boolean; cellDates?: boolean }
): WorkBook;

// bookType: 'xlsx' or 'xlsm' with an opaque !vbaProject (see internal/xlsx-writer.cjs and index.cjs's `write` doc comment
// for exactly what's supported: strings/numbers/booleans/dates/formulas, multiple
// worksheets, merges, sheet visibility, a basic number-format subset, hidden rows/
// columns). `type` has no default, matching the oracle (`XLSX.write(wb, {})` throws
// "Unrecognized type undefined" there too) — it must be given explicitly.
export type BookType = 'xlsx';

export interface WritingOptions {
  bookType?: BookType;
  type: 'buffer' | 'array' | 'base64';
}

// Return type is `Uint8Array`, not `Buffer` (Node's Buffer subclasses Uint8Array, so a
// real `type: 'buffer'` result satisfies this too) — this package has no @types/node
// dependency, matching read()'s own `data: Uint8Array | ...` parameter above rather than
// introducing a types-only dependency this package's existing exports don't need either.
export function write(workbook: WorkBook, opts: WritingOptions): Uint8Array | ArrayBuffer | string;

// Node-only file-path entry points, same two-names-one-function shape as readFile/
// readFileSync (`XLSX.writeFile === XLSX.writeFileSync`, confirmed live). The BROWSER
// build exports both names too, but they throw `ELIXCEE_UNSUPPORTED_IN_BROWSER` — there
// is no filesystem to write a path to there; call `write()` and hand the bytes to a
// download flow instead.
export function writeFile(workbook: WorkBook, filename: string, opts?: { bookType?: BookType }): void;
export function writeFileSync(workbook: WorkBook, filename: string, opts?: { bookType?: BookType }): void;

export function encode_col(col: number): string;
export function decode_col(colstr: string): number;
export function encode_row(row: number): string;
export function decode_row(rowstr: string): number;
export function encode_cell(cell: CellAddress): string;
export function decode_cell(cellstr: string): CellAddress;
export function encode_range(range: Range): string;
export function encode_range(start: CellAddress | string, end: CellAddress | string): string;
export function decode_range(range: string): Range;
export function split_cell(cellstr: string): [string, string];

export function book_new(): WorkBook;
export function book_append_sheet(
  workbook: WorkBook,
  worksheet: WorkSheet,
  name?: string,
  roll?: boolean
): string;
export function book_set_sheet_visibility(
  workbook: WorkBook,
  sheet: number | string,
  visibility: 0 | 1 | 2
): void;

export function aoa_to_sheet<T>(data: T[][], opts?: AOA2SheetOpts): WorkSheet;
export function sheet_add_aoa<T>(ws: WorkSheet, data: T[][], opts?: SheetAOAOpts): WorkSheet;
export function json_to_sheet<T>(data: T[], opts?: SheetJSONOpts): WorkSheet;
export function sheet_add_json<T>(ws: WorkSheet, data: T[], opts?: SheetJSONOpts): WorkSheet;

// Mirrors the oracle's own Table2SheetOpts (types/index.d.ts) field-for-field.
export interface Table2SheetOpts extends OriginOption {
  WTF?: boolean;
  bookVBA?: boolean;
  cellDates?: boolean;
  sheetStubs?: boolean;
  cellStyles?: boolean;
  password?: string;
  dateNF?: string | number;
  /** Name of Worksheet (for single-sheet formats) */
  sheet?: string;
  /** If true, plaintext parsing will not parse values */
  raw?: boolean;
  /** If >0, read the first sheetRows rows */
  sheetRows?: number;
  /** If true, hidden rows and cells will not be parsed */
  display?: boolean;
}

// Mirrors the oracle's own signatures exactly: `data: any`, not `HTMLTableElement`. The
// oracle's real .d.ts types this as `any` too (confirmed: `table_to_sheet(data: any,
// opts?: Table2SheetOpts): WorkSheet` in types/index.d.ts) — narrowing to
// HTMLTableElement would REJECT code the oracle's own types accept (a plain duck-typed
// object, or any non-DOM-lib TypeScript project passing a real element typed as `any`),
// which is exactly the kind of tightening Phase 1B-3's review prohibited. Passing a real
// HTMLTableElement still works fine under `any` — it's simply not required, matching the
// oracle. See packages/xlsx/test/smoke-dom.ts for a DOM-lib compile check that a real
// HTMLTableElement is ALSO accepted, and package.json's `typecheck:dom` script.
export function sheet_add_dom(ws: WorkSheet, data: any, opts?: Table2SheetOpts): WorkSheet;
export function table_to_sheet(data: any, opts?: Table2SheetOpts): WorkSheet;
export function table_to_book(data: any, opts?: Table2SheetOpts): WorkBook;

// Not present in xlsx@0.20.3's own types/index.d.ts at all (confirmed: no `get_cell`
// entry there) even though it's a real runtime export (`sheet_get_cell: ws_get_cell_stub`
// in the oracle's own source) — this is pure addition, not a narrowing of any existing
// oracle declaration. Mirrors the runtime's 3 call shapes exactly.
export function sheet_get_cell(ws: WorkSheet, ref: string): CellObject;
export function sheet_get_cell(ws: WorkSheet, cell: CellAddress): CellObject;
export function sheet_get_cell(ws: WorkSheet, row: number, col?: number): CellObject;

export function format_cell(cell: CellObject, v?: unknown, opts?: { dateNF?: string | number }): string;
export function cell_set_number_format(cell: CellObject, fmt: string | number): CellObject;
export function sheet_new(opts?: { dense?: boolean }): WorkSheet;

// Mirrors xlsx@0.20.3's own overload set for the covered call shapes, including the
// non-generic overloads below the generic one, even though normal TS overload resolution
// makes them largely unreachable in practice, so any call site pattern the real oracle's
// types accept is still accepted here.
export function sheet_to_json<T>(worksheet: WorkSheet, opts?: Sheet2JSONOpts): T[];
export function sheet_to_json(worksheet: WorkSheet, opts?: Sheet2JSONOpts): any[][];
export function sheet_to_json(worksheet: WorkSheet, opts?: Sheet2JSONOpts): any[];

// Not present in xlsx@0.20.3's own types/index.d.ts at all (confirmed absent, the same
// gap class as sheet_get_cell) despite being a real runtime export — a literal alias for
// sheet_to_json (confirmed live: same function object, same .name). Typed identically to
// sheet_to_json's own overload set for that reason.
export function sheet_to_row_object_array<T>(worksheet: WorkSheet, opts?: Sheet2JSONOpts): T[];
export function sheet_to_row_object_array(worksheet: WorkSheet, opts?: Sheet2JSONOpts): any[][];
export function sheet_to_row_object_array(worksheet: WorkSheet, opts?: Sheet2JSONOpts): any[];

export function sheet_to_html(worksheet: WorkSheet, options?: Sheet2HTMLOpts): string;

export function sheet_to_formulae(worksheet: WorkSheet): string[];
export function sheet_to_csv(worksheet: WorkSheet, options?: Sheet2CSVOpts): string;
export function sheet_to_txt(worksheet: WorkSheet, options?: Sheet2TXTOpts): string;

export function cell_set_hyperlink(cell: CellObject, target: string, tooltip?: string): CellObject;
export function cell_set_internal_link(cell: CellObject, target: string, tooltip?: string): CellObject;
export function cell_add_comment(cell: CellObject, text: string, author?: string): void;
export function sheet_set_array_formula(
  ws: WorkSheet,
  range: Range | string,
  formula: string,
  dynamic?: boolean
): WorkSheet;

export const consts: XLSXConsts;

export interface SSFModule {
  format(fmt: string | number, value: unknown, opts?: { date1904?: boolean; dateNF?: string; table?: Record<number, string> }): string;
  /** `format` for each of `values`; much faster than calling it in a loop for numbers. */
  formatBatch(fmt: string | number, values: ArrayLike<unknown>, opts?: { date1904?: boolean; dateNF?: string; table?: Record<number, string> }): string[];
  is_date(fmt: string): boolean;
  get_table(): Record<number, string>;
  load(fmt: string, idx?: number): number;
  load_table(table: Record<number, string>): void;
  parse_date_code(value: number, opts?: { date1904?: boolean }, b2?: boolean): unknown;
  version?: string;
}

export const SSF: SSFModule;

export const utils: {
  encode_col: typeof encode_col;
  encode_row: typeof encode_row;
  encode_cell: typeof encode_cell;
  encode_range: typeof encode_range;
  decode_col: typeof decode_col;
  decode_row: typeof decode_row;
  split_cell: typeof split_cell;
  decode_cell: typeof decode_cell;
  decode_range: typeof decode_range;
  format_cell: typeof format_cell;
  sheet_new: typeof sheet_new;
  sheet_add_aoa: typeof sheet_add_aoa;
  sheet_add_json: typeof sheet_add_json;
  sheet_add_dom: typeof sheet_add_dom;
  aoa_to_sheet: typeof aoa_to_sheet;
  json_to_sheet: typeof json_to_sheet;
  table_to_sheet: typeof table_to_sheet;
  table_to_book: typeof table_to_book;
  sheet_to_csv: typeof sheet_to_csv;
  sheet_to_txt: typeof sheet_to_txt;
  sheet_to_json: typeof sheet_to_json;
  sheet_to_html: typeof sheet_to_html;
  sheet_to_formulae: typeof sheet_to_formulae;
  sheet_to_row_object_array: typeof sheet_to_row_object_array;
  sheet_get_cell: typeof sheet_get_cell;
  book_new: typeof book_new;
  book_append_sheet: typeof book_append_sheet;
  book_set_sheet_visibility: typeof book_set_sheet_visibility;
  cell_set_number_format: typeof cell_set_number_format;
  cell_set_hyperlink: typeof cell_set_hyperlink;
  cell_set_internal_link: typeof cell_set_internal_link;
  cell_add_comment: typeof cell_add_comment;
  sheet_set_array_formula: typeof sheet_set_array_formula;
  consts: typeof consts;
};
