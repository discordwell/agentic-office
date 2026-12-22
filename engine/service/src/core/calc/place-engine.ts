// Formulas about places: ROW and COLUMN of what INDEX gives, a range whose end INDEX or OFFSET gives,
// B2:INDEX(B2:B13,E1), and OFFSET from what INDEX gives, where IronCalc 0.9.1 takes the value for the place or reads no
// range; and SHEET of a reference. Each is worked out from the rows and columns the call names in cells ao can place.
import type { RangeAt } from "@agentic-office/types";
import { functionName, type FormulaNode } from "../formula/index.ts";
import { ofNamedRows } from "./named-rows.ts";
import type { Rewriting, Rule } from "./rewriting.ts";
import { inner, type CallNode } from "./sources.ts";

/** The first and last row and column of a place, each as a formula. */
interface Place {
  readonly sheet: RangeAt["sheet"];
  /** Names the formula gives values to, each with its value, before it reads the place. */
  readonly names: readonly string[];
  /** The error the place is, or null, as a formula: INDEX past its cells is #REF!. */
  readonly error: string | null;
  readonly top: string;
  readonly bottom: string;
  readonly left: string;
  readonly right: string;
}

const callOf = (n: FormulaNode | null | undefined, fn: string): CallNode | null => {
  const x = n == null ? null : inner(n);
  return x?.kind === "call" && functionName(x.name) === fn ? x : null;
};

/** The row and column arguments of an INDEX over cells: one alone runs along a single row or column. */
function argumentsOf(
  call: CallNode,
  cells: RangeAt,
): readonly [FormulaNode | null, FormulaNode | null] | null {
  const [, first, second] = call.args;
  if (first === undefined || call.args.length > 3) return null;
  if (call.args.length === 3) return [first, second ?? null];
  if (cells.top === cells.bottom) return [null, first];
  return cells.left === cells.right ? [first, null] : null;
}

/** The place INDEX gives; an argument left out or 0 is every row, or every column. */
function indexed(call: CallNode, r: Rewriting): Place | null {
  const [table] = call.args;
  const source = table == null ? null : r.source(table);
  if (source?.kind !== "cells") return null;
  const cells = source.range;
  const nth = argumentsOf(call, cells);
  if (nth === null || nth.some((n) => n !== null && r.many(n))) return null;
  const names: string[] = [];
  const [row, col] = nth.map((n) => {
    if (n === null) return "0";
    const name = r.name();
    names.push(name, `INT(${r.text(n)})`);
    return name;
  });
  const [height, width] = [cells.bottom - cells.top + 1, cells.right - cells.left + 1];
  const line = (at = "0", from: number, whole: number): string =>
    at === "0" ? String(whole) : `IF(${at}=0,${whole},${from - 1}+${at})`;
  return {
    sheet: cells.sheet,
    names,
    error: `IF(OR(${row}<0,${col}<0),#VALUE!,IF(OR(${row}>${height},${col}>${width}),#REF!,0))`,
    top: line(row, cells.top, cells.top),
    bottom: line(row, cells.top, cells.bottom),
    left: line(col, cells.left, cells.left),
    right: line(col, cells.left, cells.right),
  };
}

/** The place OFFSET gives, from cells or from another place. */
function moved(call: CallNode, r: Rewriting): Place | null {
  const [from, down, across, high, wide] = call.args;
  const p = from == null ? null : placed(from, r);
  const steps = [down, across, high, wide];
  if (p === null || call.args.length > 5 || steps.some((n) => n != null && r.many(n))) return null;
  const names = [...p.names];
  const [rows, cols, height, width] = steps.map((n) => {
    if (n == null) return null;
    const name = r.name();
    names.push(name, `INT(${r.text(n)})`);
    return name;
  });
  const [top, left] = [`(${p.top}+${rows ?? "0"})`, `(${p.left}+${cols ?? "0"})`];
  const bottom = height == null ? `(${p.bottom}+${rows ?? "0"})` : `(${top}+${height}-1)`;
  const right = width == null ? `(${p.right}+${cols ?? "0"})` : `(${left}+${width}-1)`;
  return { sheet: p.sheet, names, error: p.error, top, bottom, left, right };
}

function placed(n: FormulaNode, r: Rewriting): Place | null {
  const index = callOf(n, "INDEX");
  if (index !== null) return indexed(index, r);
  const offset = callOf(n, "OFFSET");
  if (offset !== null) return moved(offset, r);
  const source = r.source(n);
  if (source?.kind !== "cells") return null;
  const { sheet, top, bottom, left, right } = source.range;
  const [t, b, l, e] = [top, bottom, left, right].map(String);
  return { sheet, names: [], error: null, top: t ?? "", bottom: b ?? "", left: l ?? "", right: e ?? "" };
}

const named = (names: readonly string[], body: string): string =>
  names.length === 0 ? body : `_xlfn.LET(${names.join(",")},${body})`;

/** ROW or COLUMN of what INDEX gives, or of the cells a text names. */
const line =
  (of: "top" | "left"): Rule =>
  (call, r) => {
    const index = call.args.length === 1 ? callOf(call.args[0], "INDEX") : null;
    const p = index === null ? null : indexed(index, r);
    return p === null ? ofNamedRows(call, r) : named(p.names, `(${p.error}+${p[of]})`);
  };

/** The cells of a place, as OFFSET from the first cell of its sheet. */
function cellsOf(p: Place, r: Rewriting): string {
  const home = r.area({ sheet: p.sheet, top: 1, left: 1, bottom: 1, right: 1 }).split(":")[0] ?? "";
  const size = `${p.bottom}-${p.top}+1,${p.right}-${p.left}+1`;
  const top = p.error === null ? `${p.top}-1` : `${p.error}+${p.top}-1`;
  return named(p.names, `OFFSET(${home},${top},${p.left}-1,${size})`);
}

const isCall = (n: FormulaNode): boolean => inner(n).kind === "call";

/** The range between two places, one or both of which a call gives; null where the engine reads it as it stands. */
export function between(left: FormulaNode, right: FormulaNode, r: Rewriting): string | null {
  if (!isCall(left) && !isCall(right)) return null;
  const [a, b] = [placed(left, r), placed(right, r)];
  if (a === null || b === null || a.sheet !== b.sheet)
    return isCall(right) && !isCall(left) ? r.refuse(UNPLACED) : null;
  const [top, bottom, first, last] = [r.name(), r.name(), r.name(), r.name()];
  const wrong = [a.error, b.error].filter((e) => e !== null);
  const names = [
    ...a.names,
    ...b.names,
    top,
    [...wrong, `MIN(${a.top},${b.top})`].join("+"),
    bottom,
    `MAX(${a.bottom},${b.bottom})`,
    first,
    `MIN(${a.left},${b.left})`,
    last,
    `MAX(${a.right},${b.right})`,
  ];
  return cellsOf({ sheet: a.sheet, names, error: null, top, bottom, left: first, right: last }, r);
}
const UNPLACED =
  "a range that ends at what a function gives, which IronCalc does not read: write its end by INDEX or OFFSET, as B2:INDEX(B2:B99,E1), or the range as one OFFSET(B2,0,0,E1,1)";

/** What INDEX or OFFSET gives as cells, where a function takes a reference; null for any other expression. */
export function reference(n: FormulaNode, r: Rewriting): string | null {
  const p = isCall(n) ? placed(n, r) : null;
  return p === null ? null : cellsOf(p, r);
}

/** OFFSET from what INDEX gives. */
const offset: Rule = (call, r) => {
  const p = callOf(call.args[0], "INDEX") === null ? null : moved(call, r);
  return p === null ? null : cellsOf(p, r);
};

/** SHEET of a reference: the place of its sheet among the tabs. */
const sheet: Rule = (call, r) => {
  const [of] = call.args;
  const s = of == null ? null : r.source(of);
  if (s?.kind !== "cells") return null;
  const at = r.places.model.sheets.findIndex((x) => x.key === s.range.sheet);
  return at < 0 ? null : String(at + 1);
};

export const placeRules: ReadonlyMap<string, Rule> = new Map<string, Rule>([
  ["ROW", line("top")],
  ["COLUMN", line("left")],
  ["OFFSET", offset],
  ["SHEET", sheet],
]);
