// A piece of <sheetData> (ECMA-376 Part 1) read by its tokens, where scan.ts gives up on it: rows with their properties,
// and each <c> with its type, cached value, style, formula and metadata. A row or cell without r follows the one before
// it, as the schema allows. Children are matched by their tag with the prefix <sheetData> carries, which every writer
// seen uses throughout.
import { ERROR_VALUES } from "@agentic-office/contracts";
import { columnNumber, type XfIndex } from "@agentic-office/types";
import { attributesOf, childElements, elementRange, tagName, textContent } from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import { topElements } from "../xml/pieces.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { Columns, FORMULA, HOLDS, META, RICH, type Meta } from "./columns.ts";
import type { RawFormula } from "./formulas.ts";
import type { LineProps } from "./model.ts";
import { decodeXstring, stringItem } from "./strings.ts";
import { bool, int, num } from "./xml.ts";

/** A cell as read: what `kind` says it holds (columns.ts), with its value or its text. */
interface RawCell {
  readonly row: number;
  readonly col: number;
  readonly kind: number;
  readonly value: number;
  readonly text: string | null;
  readonly xf: number;
  readonly f: RawFormula | null;
  readonly cm: number | null;
  readonly vm: number | null;
  readonly start: number;
  readonly end: number;
}

const ERRORS: ReadonlyMap<string, number> = new Map(ERROR_VALUES.map((e, k) => [e, k]));
const REF = /^([A-Za-z]{1,3})(\d{1,7})$/u;
const DAY_MS = 86_400_000;

function attrs(t: XmlTokens, i: number): Map<string, string> {
  return new Map(attributesOf(t, i).map((a) => [a.name, decodeAttribute(a.raw)]));
}

/** An ISO 8601 date of a t="d" cell as a serial in the workbook's system. */
function serialOf(iso: string, date1904: boolean): number | null {
  // A date alone parses as UTC; a date and time with no zone is local to the file, so it is read as UTC too.
  const ms = Date.parse(!iso.includes("T") || /[zZ]|[+-]\d\d:\d\d$/u.test(iso) ? iso : `${iso}Z`);
  if (Number.isNaN(ms)) return null;
  const days = (ms - Date.UTC(1899, 11, 30)) / DAY_MS;
  if (date1904) return days - 1462;
  return days < 61 ? days - 1 : days;
}

type Held = Pick<RawCell, "kind" | "value" | "text">;
const NOTHING: Held = { kind: HOLDS.nothing, value: 0, text: null };
const text = (s: string): Held => ({ kind: HOLDS.text, value: 0, text: s });

function heldBy(type: string, v: string | null, date1904: boolean): Held {
  if (v === null) return NOTHING;
  switch (type) {
    case "s":
      return { kind: HOLDS.shared, value: int(v) ?? -1, text: null };
    case "str":
      return text(decodeXstring(v));
    case "b":
      return { kind: HOLDS.bool, value: bool(v.trim(), false) ? 1 : 0, text: null };
    case "e": {
      const error = ERRORS.get(v.trim());
      return error === undefined ? text(v) : { kind: HOLDS.error, value: error, text: null };
    }
    case "d": {
      const n = serialOf(v.trim(), date1904);
      return n === null ? text(v) : { kind: HOLDS.number, value: n, text: null };
    }
    default: {
      const n = num(v);
      return n === null ? NOTHING : { kind: HOLDS.number, value: n, text: null };
    }
  }
}

function formulaOf(t: XmlTokens, i: number): RawFormula {
  const a = attrs(t, i);
  return {
    t: a.get("t") ?? "normal",
    ref: a.get("ref"),
    si: int(a.get("si")),
    text: textContent(t, i),
    r1: a.get("r1"),
    r2: a.get("r2"),
    dt2D: bool(a.get("dt2D"), false),
    dtr: bool(a.get("dtr"), false),
  };
}

type Tag = (local: string) => string;

function cellOf(t: XmlTokens, i: number, row: number, col: number, tag: Tag, date1904: boolean): RawCell {
  const a = attrs(t, i);
  const type = a.get("t") ?? "n";
  let f: RawFormula | null = null;
  let v: string | null = null;
  let inline: { text: string; rich: boolean } | null = null;
  for (const k of childElements(t, i)) {
    const name = tagName(t, k);
    if (name === tag("f")) f = formulaOf(t, k);
    else if (name === tag("v")) v = textContent(t, k);
    else if (name === tag("is")) inline = stringItem(t, k, (el, local) => tagName(t, el) === tag(local));
  }
  const held = type !== "inlineStr" ? heldBy(type, v, date1904) : inline === null ? NOTHING : text(inline.text);
  const range = elementRange(t, i);
  return {
    row,
    col,
    ...held,
    kind: held.kind | (inline?.rich === true ? RICH : 0),
    xf: int(a.get("s")) ?? 0,
    f,
    cm: int(a.get("cm")),
    vm: int(a.get("vm")),
    start: range.from,
    end: range.to,
  };
}

function rowProps(a: ReadonlyMap<string, string>): LineProps {
  return {
    hidden: bool(a.get("hidden"), false),
    outline: int(a.get("outlineLevel")) ?? 0,
    xf: bool(a.get("customFormat"), false) ? ((int(a.get("s")) ?? 0) as XfIndex) : null,
    size: num(a.get("ht")),
  };
}

/** A cell written twice keeps its first <c>: the columns hold one cell per address. */
function onceEach(cells: readonly RawCell[]): readonly RawCell[] {
  const inOrder = cells.every((c, k) => {
    const last = cells[k - 1];
    return last === undefined || last.row < c.row || (last.row === c.row && last.col < c.col);
  });
  if (inOrder) return cells;
  const seen = new Set<number>();
  const first = cells.filter((c) => {
    const key = c.row * 16_385 + c.col;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
  return first.toSorted((a, b) => a.row - b.row || a.col - b.col);
}

function columnsOf(all: readonly RawCell[], held: Pick<Columns, "top" | "bottom" | "props" | "byHand">): Columns {
  const cells = onceEach(all);
  const rows: number[] = [];
  const first: number[] = [];
  const texts: string[] = [];
  const formulas = new Map<number, RawFormula>();
  const metas = new Map<number, Meta>();
  const values = new Float64Array(cells.length);
  const kinds = new Uint8Array(cells.length);
  for (const [n, c] of cells.entries()) {
    if (rows.at(-1) !== c.row) {
      rows.push(c.row);
      first.push(n);
    }
    if (c.f !== null) formulas.set(n, c.f);
    if (c.cm !== null || c.vm !== null) metas.set(n, { cm: c.cm, vm: c.vm });
    kinds[n] = c.kind | (c.f === null ? 0 : FORMULA) | (c.cm === null && c.vm === null ? 0 : META);
    values[n] = c.text === null ? c.value : texts.push(c.text) - 1;
  }
  first.push(cells.length);
  return new Columns({
    isInOrder: false,
    ...held,
    rows: Uint32Array.from(rows),
    first: Uint32Array.from(first),
    cols: Uint16Array.from(cells, (c) => c.col),
    xfs: Int32Array.from(cells, (c) => c.xf),
    kinds,
    values,
    starts: Uint32Array.from(cells, (c) => c.start),
    ends: Uint32Array.from(cells, (c) => c.end),
    texts,
    formulas,
    metas,
  });
}

export interface RowsRead {
  readonly columns: Columns;
  /** Every row and cell says where it stands, each row after the one before: the piece reads the same wherever it is. */
  readonly isPlaced: boolean;
}

/** The rows of a piece's tokens, `prefix` being the one <sheetData> carries. */
export function readRows(t: XmlTokens, prefix: string, date1904: boolean): RowsRead {
  const tag: Tag = (local) => prefix + local;
  const cells: RawCell[] = [];
  const rows = new Map<number, LineProps>();
  const byHand = new Set<number>();
  let r = 0;
  let [top, bottom, isPlaced] = [0, 0, true];
  for (const rowEl of topElements(t)) {
    if (tagName(t, rowEl) !== tag("row")) continue;
    const a = attrs(t, rowEl);
    const own = int(a.get("r"));
    if (own === null || own <= bottom) isPlaced = false;
    r = own ?? r + 1;
    // The first row written need not be the topmost.
    top = top === 0 ? r : Math.min(top, r);
    bottom = Math.max(bottom, r);
    const props = rowProps(a);
    if (props.hidden || props.outline !== 0 || props.xf !== null || props.size !== null)
      rows.set(r, props);
    if (props.size !== null && bool(a.get("customHeight"), false)) byHand.add(r);
    let col = 0;
    for (const c of childElements(t, rowEl)) {
      if (tagName(t, c) !== tag("c")) continue;
      const ref = REF.exec(attributesOf(t, c).find((x) => x.name === "r")?.raw ?? "");
      if (ref === null || Number(ref[2]) !== r) isPlaced = false;
      col = ref === null ? col + 1 : columnNumber(ref[1] ?? "");
      cells.push(cellOf(t, c, ref === null ? r : Number(ref[2]), col, tag, date1904));
    }
  }
  return { columns: columnsOf(cells, { top, bottom, props: [...rows], byHand: [...byHand] }), isPlaced };
}
