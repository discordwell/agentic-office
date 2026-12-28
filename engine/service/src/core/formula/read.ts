// A formula's references, functions and volatility, with sheet names resolved to keys.
import { FUNCTION_CATALOG } from "@agentic-office/contracts";
import { MAX_COLS, MAX_ROWS, type Area, type SheetKey } from "@agentic-office/types";
import { functionName } from "./prefixes.ts";
import type { RefToken } from "./print.ts";
import { readStructured } from "./structured.ts";
import type { CellText, Target, Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";
import type { FormulaReading, FormulaRef, SheetNames, Span, Volatility } from "./types.ts";

const EXTERNAL_BOOK = /^\[(\d+)\]$/u;
/** The operators @ and # as the file holds them; they are not functions a person calls. */
const OPERATOR_FUNCTIONS = new Set(["SINGLE", "ANCHORARRAY"]);

export const UNPARSED: FormulaReading = {
  parsed: false,
  refs: [],
  functions: [],
  volatile: "indirect",
};

/** An area's rows and columns in order, with the "$" of each bound: [top, left, bottom, right]. */
export function areaOf(
  a: CellText,
  b: CellText,
): { readonly range: Area; readonly absolute: readonly [boolean, boolean, boolean, boolean] } {
  const [top, bottom] = a.row.n <= b.row.n ? [a.row, b.row] : [b.row, a.row];
  const [left, right] = a.col.n <= b.col.n ? [a.col, b.col] : [b.col, a.col];
  return {
    range: { top: top.n, left: left.n, bottom: bottom.n, right: right.n },
    absolute: [top.abs, left.abs, bottom.abs, right.abs],
  };
}

/** The cells a target covers, for a 3D reference; null for a name or a structured reference. */
function coverOf(t: Target): Area | null {
  switch (t.kind) {
    case "cell":
      return areaOf(t.a, t.a).range;
    case "area":
      return areaOf(t.a, t.b).range;
    case "rows":
      return {
        top: Math.min(t.a.n, t.b.n),
        left: 1,
        bottom: Math.max(t.a.n, t.b.n),
        right: MAX_COLS,
      };
    case "cols":
      return {
        top: 1,
        left: Math.min(t.a.n, t.b.n),
        bottom: MAX_ROWS,
        right: Math.max(t.a.n, t.b.n),
      };
    case "name":
    case "error":
    case "structured":
      return null;
  }
}

function onSheet(t: Target, sheet: SheetKey | null, span: Span): FormulaRef | null | "unread" {
  switch (t.kind) {
    case "cell":
    case "area": {
      const { range, absolute } = areaOf(t.a, t.kind === "cell" ? t.a : t.b);
      return { kind: t.kind === "cell" ? "cell" : "range", sheet, range, absolute, span };
    }
    case "rows":
    case "cols":
      return {
        kind: t.kind === "rows" ? "whole_rows" : "whole_cols",
        sheet,
        first: Math.min(t.a.n, t.b.n),
        last: Math.max(t.a.n, t.b.n),
        span,
      };
    case "name":
      return { kind: "name", sheet, name: t.name, span };
    case "error":
      return null;
    case "structured": {
      const s = readStructured(t.body);
      if (s === null) return "unread";
      const table = t.table === "" ? null : t.table;
      return {
        kind: "structured",
        table,
        column: s.column,
        toColumn: s.toColumn,
        item: s.item,
        span,
      };
    }
  }
}

/** One reference token as a FormulaRef; null when it reads nothing (#REF!); "unread" when it cannot be placed. */
export function refOf(t: RefToken, sheets: SheetNames): FormulaRef | null | "unread" {
  const span: Span = [t.start, t.end];
  const p = t.prefix;
  if (p === null) return onSheet(t.target, null, span);
  if (p.book !== null) {
    const book = EXTERNAL_BOOK.exec(p.book);
    return book === null ? "unread" : { kind: "external", book: Number(book[1]), span };
  }
  if (t.target.kind === "error") return null;
  const first = p.first === null ? null : sheets.key(p.first);
  if (first === null) return "unread";
  if (p.last === null) return onSheet(t.target, first, span);
  const last = sheets.key(p.last);
  const range = coverOf(t.target);
  return last === null || range === null
    ? "unread"
    : { kind: "three_d", sheets: [first, last], range, span };
}

function volatilityOf(functions: readonly string[]): Volatility {
  let out: Volatility = "none";
  for (const f of functions) {
    const v = FUNCTION_CATALOG.functions.get(f)?.volatile ?? "none";
    if (v === "indirect") return v;
    if (v === "environment") out = v;
  }
  return out;
}

/** They add up a range as large as the one they look at, from its own first cell, however large it is written. */
const SIZED = new Set(["SUMIF", "AVERAGEIF"]);

/** A call as its tokens go by: for each argument the place of the reference it is, null for anything else. */
interface Call {
  readonly name: string;
  readonly args: (number | null | undefined)[];
}

/** The reading of tokens the tokenizer produced. */
export function readTokens(tokens: Tokens, sheets: SheetNames): FormulaReading {
  const refs: FormulaRef[] = [];
  const functions: string[] = [];
  const sized: (readonly [number, number])[] = [];
  const calls: Call[] = [];
  let name = "";
  /** Says what the argument at hand is: one thing alone, or no reference. */
  const is = (what: number | null): void => {
    const args = calls.at(-1)?.args;
    if (args !== undefined) args[args.length - 1] = args.at(-1) === undefined ? what : null;
  };
  for (const t of tokens.list) {
    if (t.kind === "func") {
      is(null);
      name = functionName(t.name);
      if (!OPERATOR_FUNCTIONS.has(name) && !functions.includes(name)) functions.push(name);
    } else if (t.kind === "ref") {
      const ref = refOf(t, sheets);
      if (ref === "unread") return UNPARSED;
      is(ref === null ? null : refs.length);
      if (ref !== null) refs.push(ref);
    } else if (t.kind === "open") {
      calls.push({ name, args: [undefined] });
      name = "";
    } else if (t.kind === "brace_open") {
      is(null);
      calls.push({ name: "", args: [undefined] });
    } else if (t.kind === "brace_close") calls.pop();
    else if (t.kind === "close") {
      const call = calls.pop();
      const [looked, , summed] = call?.args ?? [];
      if (call !== undefined && SIZED.has(call.name) && looked != null && summed != null) sized.push([looked, summed]);
    } else if (t.kind === "comma") calls.at(-1)?.args.push(undefined);
    else if (t.kind !== "space") is(null);
  }
  return { parsed: true, refs, ...(sized.length === 0 ? {} : { sized }), functions, volatile: volatilityOf(functions) };
}

/** What a formula reads. `stored` is the formula as the file holds it, with no leading "=". */
export function readFormula(stored: string, sheets: SheetNames): FormulaReading {
  const t = tokenizeFormula(stored);
  return t.ok ? readTokens(t.tokens, sheets) : UNPARSED;
}
