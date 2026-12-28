// <sheetData> (ECMA-376 Part 1): rows with their properties, and each <c> with its type, cached value, style, formula
// and metadata. A row or cell without r follows the one before it, as the schema allows. Children are matched by
// their tag with the prefix <sheetData> carries, which every writer seen uses throughout.
import { ERROR_VALUES, type ErrorValue } from "@agentic-office/contracts";
import { columnNumber, type CellAt, type SheetKey, type XfIndex } from "@agentic-office/types";
import { attributesOf, childElements, elementRange, tagName, textContent } from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import { earlier, type Copied } from "../xml/again.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { CellInput, CellValue, LineProps, SharedStrings, Src } from "./model.ts";
import type { RawFormula } from "./formulas.ts";
import { decodeXstring, goesOn, stringItem } from "./strings.ts";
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
  /** Its element, counted from the start of its row's. */
  readonly inRow: Src;
}
/** One row as read: the same object for as long as its element says the same, wherever in the part it stands. */
export interface RowBody {
  readonly n: number;
  readonly cells: readonly RawCell[];
  readonly props: LineProps | null;
  /** Someone set its height by hand. */
  readonly byHand: boolean;
  /** It says its own number, and its cells are its own, from left to right. */
  readonly isPlain: boolean;
  /** The cells that others share the formula of. */
  readonly masters: readonly RawCell[];
  /** One of them holds an array or a data table, which other cells belong to. */
  readonly spans: boolean;
}
export interface SheetDataRead {
  readonly bodies: readonly RowBody[];
  /** Where the element of each starts in the part. */
  readonly starts: readonly number[];
  readonly rows: ReadonlyMap<number, LineProps>;
  /** The rows whose height someone set by hand (customHeight). */
  readonly byHand: ReadonlySet<number>;
}

export const NO_ROWS: SheetDataRead = { bodies: [], starts: [], rows: new Map(), byHand: new Set() };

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
  readonly tag: (local: string) => string;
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

function cellOf(t: XmlTokens, i: number, row: number, col: number, ctx: Context, start: number): RawCell {
  const a = attrs(t, i);
  const type = a.get("t") ?? "n";
  let f: RawFormula | null = null;
  let v: string | null = null;
  let inline: { text: string; rich: boolean } | null = null;
  for (const k of childElements(t, i)) {
    const name = tagName(t, k);
    if (name === ctx.tag("f")) f = formulaOf(t, k);
    else if (name === ctx.tag("v")) v = textContent(t, k);
    else if (name === ctx.tag("is")) inline = stringItem(t, k);
  }
  const at = { sheet: ctx.sheet, row, col };
  const cached: CellValue | null =
    type === "inlineStr"
      ? inline === null
        ? null
        : { kind: "text", s: inline.text }
      : cachedOf(type, v, ctx.strings, ctx.date1904);
  const index = type === "s" && v !== null ? (int(v) ?? -1) : -1;
  const range = elementRange(t, i);
  return {
    at,
    cached,
    constant: constantOf(cached),
    xf: (int(a.get("s")) ?? 0) as XfIndex,
    f,
    cm: int(a.get("cm")),
    vm: int(a.get("vm")),
    rich: inline?.rich === true || (index >= 0 && ctx.strings.isRich(index)),
    inRow: { start: range.from - start, end: range.to - start },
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

/** One <row> read; `next`: its number where it says none. */
function rowOf(t: XmlTokens, el: number, next: number, ctx: Context): RowBody {
  const a = attrs(t, el);
  const own = int(a.get("r"));
  const n = own ?? next;
  const props = rowProps(a);
  const start = t.start[el] ?? 0;
  const cells: RawCell[] = [];
  let col = 0;
  let isPlain = own !== null;
  for (const c of childElements(t, el)) {
    if (tagName(t, c) !== ctx.tag("c")) continue;
    const ref = REF.exec(attributesOf(t, c).find((x) => x.name === "r")?.raw ?? "");
    const at = ref === null ? col + 1 : columnNumber(ref[1] ?? "");
    const row = ref === null ? n : Number(ref[2]);
    if (row !== n || at <= col) isPlain = false;
    col = at;
    cells.push(cellOf(t, c, row, col, ctx, start));
  }
  return {
    n,
    cells,
    props: props.hidden || props.outline !== 0 || props.xf !== null || props.size !== null ? props : null,
    byHand: props.size !== null && bool(a.get("customHeight"), false),
    isPlain,
    masters: cells.filter((c) => c.f?.t === "shared" && c.f.si !== null && c.f.text !== ""),
    spans: cells.some((c) => c.f !== null && (c.f.t === "array" || c.f.t === "dataTable")),
  };
}

/** The rows of a part as they were read, by the tokens of their elements: -1 for one that says no number. */
interface RowsRead {
  readonly ctx: Pick<Context, "sheet" | "strings" | "date1904"> & { readonly prefix: string };
  readonly els: readonly number[];
  readonly bodies: readonly RowBody[];
}
const READ = new WeakMap<XmlTokens, RowsRead>();

/** The rows of an earlier version of the part, asked for in the order of the new one's elements. */
class Before {
  readonly #was: RowsRead;
  readonly #copied: readonly Copied[];
  readonly #pair: Int32Array;
  #run = 0;
  #row = 0;

  constructor(t: XmlTokens, was: RowsRead, copied: readonly Copied[]) {
    [this.#was, this.#copied, this.#pair] = [was, copied, t.pair];
  }

  /** The row whose element, whole, is the one at token `el` now. */
  body(el: number): RowBody | undefined {
    const end = Math.max(el, this.#pair[el] ?? el);
    let run = this.#copied[this.#run];
    while (run !== undefined && run.at + run.to - run.from <= el) run = this.#copied[++this.#run];
    if (run === undefined || el < run.at || end >= run.at + run.to - run.from) return undefined;
    const token = el - run.at + run.from;
    const { els, bodies } = this.#was;
    // Rows go up in both parts but where some were put in another order.
    if ((els[this.#row] ?? 0) > token) this.#row = 0;
    while (this.#row < els.length && (els[this.#row] ?? 0) < token) this.#row++;
    return els[this.#row] === token ? bodies[this.#row] : undefined;
  }
}

export function readSheetData(
  t: XmlTokens,
  sheetData: number,
  sheet: SheetKey,
  strings: SharedStrings,
  date1904: boolean,
): SheetDataRead {
  const name = tagName(t, sheetData);
  const prefix = name.slice(0, name.length - "sheetData".length);
  const ctx: Context = { sheet, strings, date1904, tag: (local) => prefix + local };
  const had = earlier(t, (was) => {
    const k = READ.get(was);
    return k !== undefined && k.ctx.sheet === sheet && k.ctx.date1904 === date1904 && k.ctx.prefix === prefix && goesOn(k.ctx.strings, strings) ? k : undefined;
  });
  const before = had === null ? null : new Before(t, had.was, had.copied);
  const [bodies, starts, els]: [RowBody[], number[], number[]] = [[], [], []];
  const rows = new Map<number, LineProps>();
  const byHand = new Set<number>();
  const tag = ctx.tag("row");
  let r = 0;
  for (const el of childElements(t, sheetData)) {
    if (tagName(t, el) !== tag) continue;
    const body = before?.body(el) ?? rowOf(t, el, r + 1, ctx);
    r = body.n;
    if (body.props !== null) rows.set(r, body.props);
    if (body.byHand) byHand.add(r);
    bodies.push(body);
    starts.push(t.start[el] ?? 0);
    els.push(body.isPlain ? el : -1);
  }
  READ.set(t, { ctx: { sheet, strings, date1904, prefix }, els, bodies });
  return { bodies, starts, rows, byHand };
}
