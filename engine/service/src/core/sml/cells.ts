// <sheetData> (ECMA-376 Part 1): rows with their properties, and each <c> with its type, cached value, style, formula
// and metadata. A row or cell without r follows the one before it, as the schema allows. Children are matched by
// their tag with the prefix <sheetData> carries, which every writer seen uses throughout. A row whose tokens were taken
// over from the part's earlier text is the row that was read of them.
import { ERROR_VALUES, type ErrorValue } from "@agentic-office/contracts";
import { columnNumber, type CellAt, type SheetKey, type XfIndex } from "@agentic-office/types";
import { attributesOf, childElements, tagName, textContent } from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import { earlier, type Copied } from "../xml/again.ts";
import { TOKEN, type XmlTokens } from "../xml/tokenize.ts";
import type { CellInput, CellValue, LineProps, SharedStrings, Src } from "./model.ts";
import type { RawFormula } from "./formulas.ts";
import type { Made } from "./store.ts";
import { decodeXstring, stringItem } from "./strings.ts";
import { bool, int, num } from "./xml.ts";

/** A cell as read, before its formula and role are settled. */
export interface RawCell {
  readonly at: CellAt;
  readonly cached: CellValue | null;
  readonly constant: CellInput;
  readonly xf: XfIndex;
  readonly f: RawFormula | null;
  readonly cm: number | null;
  readonly vm: number | null;
  readonly rich: boolean;
  /** Its <c>, from where its row begins in the part's text. */
  readonly src: Src;
}
/** A <row> as read: the same object for as long as its element says the same, wherever in the part it stands. */
export interface RawRow {
  readonly row: number;
  readonly cells: readonly RawCell[];
  /** What it says of itself; null for one like any other. */
  readonly props: LineProps | null;
  readonly byHand: boolean;
  /** Those of its cells whose formula others share. */
  readonly masters: readonly RawCell[];
  /** What the store made of its cells last (store.ts), kept here as the row is. */
  made: Made | null;
}
export interface SheetDataRead {
  readonly list: readonly RawRow[];
  /** Where each begins in the part's text: for a row written twice, where the first of the two does. */
  readonly starts: readonly number[];
  readonly rows: ReadonlyMap<number, LineProps>;
  /** The rows whose height someone set by hand (customHeight). */
  readonly byHand: ReadonlySet<number>;
}

const ERRORS: ReadonlySet<string> = new Set(ERROR_VALUES);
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

function cachedOf(
  type: string,
  v: string | null,
  strings: SharedStrings,
  date1904: boolean,
): CellValue | null {
  if (v === null) return null;
  switch (type) {
    case "s": {
      const s = strings.text(int(v) ?? -1);
      return s === undefined ? null : { kind: "text", s };
    }
    case "str":
      return { kind: "text", s: decodeXstring(v) };
    case "b":
      return { kind: "bool", b: bool(v.trim(), false) };
    case "e":
      return ERRORS.has(v.trim())
        ? { kind: "error", e: v.trim() as ErrorValue }
        : { kind: "text", s: v };
    case "d": {
      const n = serialOf(v.trim(), date1904);
      return n === null ? { kind: "text", s: v } : { kind: "number", n };
    }
    default: {
      const n = num(v);
      return n === null ? null : { kind: "number", n };
    }
  }
}

function constantOf(cached: CellValue | null): CellInput {
  if (cached === null) return { kind: "empty" };
  switch (cached.kind) {
    case "number":
      return { kind: "number", n: cached.n };
    case "text":
      return { kind: "text", s: cached.s };
    case "bool":
      return { kind: "bool", b: cached.b };
    case "error":
      return { kind: "error", e: cached.e };
  }
}

interface Context {
  readonly sheet: SheetKey;
  readonly strings: SharedStrings;
  readonly date1904: boolean;
  readonly is: typeof tagIs;
  /** The tags of a cell's value, formula and own text. */
  readonly v: string;
  readonly f: string;
  readonly inline: string;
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

function cellOf(t: XmlTokens, i: number, start: number, row: number, col: number, a: CellAttrs, ctx: Context): RawCell {
  const type = a.t ?? "n";
  let f: RawFormula | null = null;
  let v: string | null = null;
  let inline: { text: string; rich: boolean } | null = null;
  const end = t.kind[i] === TOKEN.start ? (t.pair[i] ?? i) : i;
  for (let k = i + 1; k < end; k++) {
    const kind = t.kind[k];
    if (kind !== TOKEN.start && kind !== TOKEN.empty) continue;
    if (ctx.is(t, k, ctx.v)) v = kind === TOKEN.empty ? "" : valueText(t, k);
    else if (ctx.is(t, k, ctx.f)) f = formulaOf(t, k);
    else if (ctx.is(t, k, ctx.inline)) inline = stringItem(t, k);
    k = t.pair[k] ?? k;
  }
  const at = { sheet: ctx.sheet, row, col };
  const cached: CellValue | null =
    type === "inlineStr"
      ? inline === null
        ? null
        : { kind: "text", s: inline.text }
      : cachedOf(type, v, ctx.strings, ctx.date1904);
  const index = type === "s" && v !== null ? (int(v) ?? -1) : -1;
  return {
    at,
    cached,
    constant: constantOf(cached),
    xf: (int(a.s) ?? 0) as XfIndex,
    f,
    cm: int(a.cm),
    vm: int(a.vm),
    rich: inline?.rich === true || (index >= 0 && ctx.strings.isRich(index)),
    src: { start: (t.start[i] ?? 0) - start, end: (t.start[end + 1] ?? t.source.length) - start },
  };
}

/** The text of an element that holds one run of it, as nearly every <v> does. */
function valueText(t: XmlTokens, i: number): string {
  const text = i + 1;
  if (t.pair[i] !== text + 1 || t.kind[text] !== TOKEN.text) return textContent(t, i);
  const s = t.source.slice(t.start[text], t.start[text + 1]);
  return s.includes("&") || s.includes("\r") ? textContent(t, i) : s;
}

interface CellAttrs {
  r?: string;
  s?: string;
  t?: string;
  cm?: string;
  vm?: string;
}

/** A cell's attributes that are read: r="B7" s="4" t="s", each a name, =, and a value in quotes. */
function cellAttrs(t: XmlTokens, i: number): CellAttrs {
  const out: CellAttrs = {};
  const s = t.source;
  const end = t.start[i + 1] ?? s.length;
  for (let p = t.nameEnd[i] ?? end; p < end;) {
    const c = s.charCodeAt(p);
    // A space, a slash or the tag's end.
    if (c <= 0x20 || c === 0x2f || c === 0x3e) {
      p++;
      continue;
    }
    const eq = s.indexOf("=", p);
    let open = eq + 1;
    while (s.charCodeAt(open) <= 0x20) open++;
    const close = s.indexOf(s.charAt(open), open + 1);
    const name = s.slice(p, eq).trimEnd();
    if (name === "r" || name === "s" || name === "t" || name === "cm" || name === "vm") {
      const raw = s.slice(open + 1, close);
      out[name] = raw.includes("&") ? decodeAttribute(raw) : raw;
    }
    p = close + 1;
  }
  return out;
}

function rowProps(a: ReadonlyMap<string, string>): LineProps {
  return {
    hidden: bool(a.get("hidden"), false),
    outline: int(a.get("outlineLevel")) ?? 0,
    xf: bool(a.get("customFormat"), false) ? ((int(a.get("s")) ?? 0) as XfIndex) : null,
    size: num(a.get("ht")),
  };
}

/** What was read of a sheet's rows, with the token of each row's start tag, ascending, and what it was read with. */
interface Known {
  readonly rows: readonly RawRow[];
  readonly tags: readonly number[];
  readonly beside: readonly [SheetKey, SharedStrings, boolean];
}
const KNOWN = new WeakMap<XmlTokens, Known>();

/** So many texts in the place of others are a table of other texts. */
const MOST = 1000;
/** The texts of `was` in whose place `now` has another, as an empty one for a text that no cell read; null for another table. */
function textsGone(now: SharedStrings, was: SharedStrings): ReadonlySet<string> | null {
  const out = new Set<string>();
  if (now === was) return out;
  for (let k = 0; k < was.unique && out.size <= MOST; k++) if (now.text(k) !== was.text(k) || now.isRich(k) !== was.isRich(k)) out.add(was.text(k) ?? "");
  return now.unique < was.unique || out.size > MOST ? null : out;
}

/** The rows read of the part's earlier text, by the place of their start tags now. */
function rowsBefore(t: XmlTokens, sheet: SheetKey, strings: SharedStrings, date1904: boolean): (i: number) => RawRow | undefined {
  const e = earlier(t, (was) => KNOWN.get(was));
  const none = (): undefined => undefined;
  const gone = e === null || e.was.beside[0] !== sheet || e.was.beside[2] !== date1904 ? null : textsGone(strings, e.was.beside[1]);
  if (e === null || gone === null) return none;
  const reads = (row: RawRow | undefined): boolean => gone.size > 0 && row?.cells.some((c) => c.cached?.kind === "text" && gone.has(c.cached.s)) === true;
  const { rows, tags } = e.was;
  const copied: readonly Copied[] = e.copied.toSorted((a, b) => a.at - b.at);
  let [k, next] = [0, 0];
  // Asked in order; the rows of the earlier text are met in theirs, but where some stand in another one now.
  return (i) => {
    let c = copied[k];
    while (c !== undefined && i >= c.at + c.to - c.from) c = copied[++k];
    if (c === undefined || i < c.at || (t.pair[i] ?? i) >= c.at + c.to - c.from) return undefined;
    const tag = i - c.at + c.from;
    if (tags[next] !== tag) next = placeOf(tags, tag);
    return tags[next] !== tag || reads(rows[next]) ? undefined : rows[next++];
  };
}

/** The place of the first of some ascending numbers that is not under `n`. */
function placeOf(numbers: readonly number[], n: number): number {
  let [lo, hi] = [0, numbers.length];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((numbers[mid] ?? 0) < n) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

const tagIs = (t: XmlTokens, i: number, name: string): boolean => {
  const at = (t.start[i] ?? 0) + 1;
  return (t.nameEnd[i] ?? 0) - at === name.length && t.source.startsWith(name, at);
};

export function readSheetData(
  t: XmlTokens,
  sheetData: number,
  sheet: SheetKey,
  strings: SharedStrings,
  date1904: boolean,
): SheetDataRead {
  const name = tagName(t, sheetData);
  const prefix = name.slice(0, name.length - "sheetData".length);
  const ctx: Context = { sheet, strings, date1904, is: tagIs, v: `${prefix}v`, f: `${prefix}f`, inline: `${prefix}is` };
  const [rowTag, cellTag] = [`${prefix}row`, `${prefix}c`];
  const [list, starts]: [RawRow[], number[]] = [[], []];
  const rows = new Map<number, LineProps>();
  const byHand = new Set<number>();
  const [known, tags]: [RawRow[], number[]] = [[], []];
  const before = rowsBefore(t, sheet, strings, date1904);
  // Rows go up in nearly every file: where each number stood first is looked for once one of them does not.
  let begins: Map<number, number> | null = null;
  let [r, top] = [0, 0];
  const put = (row: RawRow, start: number, tag: number | null): void => {
    list.push(row);
    starts.push(start);
    if (row.props !== null) rows.set(row.row, row.props);
    if (row.byHand) byHand.add(row.row);
    if (begins !== null && !begins.has(row.row)) begins.set(row.row, start);
    if (tag !== null) {
      known.push(row);
      tags.push(tag);
    }
    r = row.row;
    top = Math.max(top, r);
  };
  for (const rowEl of childElements(t, sheetData)) {
    if (!tagIs(t, rowEl, rowTag)) continue;
    const start = t.start[rowEl] ?? 0;
    // One that says its number, and stands once, reads the same wherever it stands.
    const was = before(rowEl);
    if (was !== undefined && was.row > top) {
      put(was, start, rowEl);
      continue;
    }
    const a = attrs(t, rowEl);
    const said = int(a.get("r"));
    const row = said ?? r + 1;
    const props = rowProps(a);
    if (row <= top) begins ??= new Map(list.map((x, k): [number, number] => [x.row, starts[k] ?? 0]).toReversed());
    const first = begins?.get(row) ?? start;
    const cells: RawCell[] = [];
    let col = 0;
    const end = t.kind[rowEl] === TOKEN.start ? (t.pair[rowEl] ?? rowEl) : rowEl;
    for (let c = rowEl + 1; c < end; c++) {
      if (t.kind[c] !== TOKEN.start && t.kind[c] !== TOKEN.empty) continue;
      if (tagIs(t, c, cellTag)) {
        const own = cellAttrs(t, c);
        const ref = own.r === undefined ? null : REF.exec(own.r);
        col = ref === null ? col + 1 : columnNumber(ref[1] ?? "");
        cells.push(cellOf(t, c, first, ref === null ? row : Number(ref[2]), col, own, ctx));
      }
      c = t.pair[c] ?? c;
    }
    const read: RawRow = {
      row,
      cells,
      props: props.hidden || props.outline !== 0 || props.xf !== null || props.size !== null ? props : null,
      byHand: props.size !== null && bool(a.get("customHeight"), false),
      masters: cells.filter((c) => c.f?.t === "shared" && c.f.si !== null && c.f.text !== ""),
      made: null,
    };
    put(read, first, said !== null && row > top && cells.every((c) => c.at.row === row) ? rowEl : null);
  }
  KNOWN.set(t, { rows: known, tags, beside: [sheet, strings, date1904] });
  return { list, starts, rows, byHand };
}
