// XMATCH and XLOOKUP as Excel searches: over the list down to its last filled cell. The nearest value is a number's
// among the list's numbers alone. IronCalc 0.9.1 takes an empty cell for 0 there and a text for more than any number. A
// number over 1 divided by TRUE is itself and over FALSE an error, which the engine's search for the next smaller passes
// over; the next larger is the next smaller of the numbers' opposites. The value itself is found by the engine, but for
// 0, for which it finds an empty cell too, and for an empty value, of which no source says which cells Excel finds;
// XLOOKUP finds nothing in a list in braces, where XMATCH does.
import type { CellValue } from "@agentic-office/contracts";
import type { FormulaNode } from "../formula/index.ts";
import { severalOf } from "./lift-engine.ts";
import type { Rewriting, Rule } from "./rewriting.ts";
import { heightOf, isLine, lengthOf, numberOf, widthOf, type CallNode, type Source } from "./sources.ts";

const EMPTY =
  'XLOOKUP or XMATCH of an empty cell or an empty text over a list with empty cells: write =IF(E2="","",XLOOKUP(E2,A2:A9,B2:B9)) for a cell not filled in yet, over the filled rows alone';

/** Whether the value is written out or typed, and neither 0 nor empty, so that the engine finds it as Excel does. */
const plain = (v: CellValue | null): boolean =>
  v !== null && !(v.kind === "number" && v.n === 0) && !(v.kind === "text" && v.s === "");

/** An argument that is a number written out, `other` where it is left out, null for any other. */
function given(call: CallNode, i: number, other: number, r: Rewriting): number | null {
  const arg = call.args[i];
  return arg == null ? other : numberOf(arg, r.t);
}

interface Search {
  readonly key: string;
  /** The position of the value looked for or of its next, the value by its name. */
  readonly position: (k: string) => string;
}

/** The position in the list of the value itself, or by a wildcard, the value by its name. */
function itself(list: string, whole: boolean, way: number, first: number, r: Rewriting): Search["position"] {
  const left = r.leave(EMPTY);
  const empty = whole ? `IF(COUNTBLANK(${list})=0,NA(),${left})` : left;
  const zero = `_xlfn.XMATCH(1,(${list}<"")*(${list}=0),0,${first})`;
  return (k) => `IF(${k}="",${empty},IF(${k}=0,${zero},_xlfn.XMATCH(${k},${list},${way},${first})))`;
}

/** Among the numbers for a number, among the texts for a text. */
function nearest(list: string, next: number, first: number): Search["position"] {
  const signed = next === 1 ? "-" : "";
  const numbers = (k: string): string => `_xlfn.XMATCH(${signed}${k},${signed}${list}/(${list}<""),-1,${first})`;
  return (k) => `IF(ISTEXT(${k}),_xlfn.XMATCH(${k},${list},${next},${first}),${numbers(k)})`;
}

/** How to search for the call's value, or null where the call as it stands gives it or searches no line of cells. */
function searchOf(call: CallNode, r: Rewriting, mode: number): Search | null {
  const [key, table] = call.args;
  if (key == null || table == null || r.many(key)) return null;
  const [way, first] = [given(call, mode, 0, r), given(call, mode + 1, 1, r)];
  const source = r.source(table);
  if (source === null || !isLine(source) || (first !== 1 && first !== -1)) return null;
  const cut = r.places.cut(source, heightOf(source) >= widthOf(source) ? "down" : "across");
  const list = r.list(cut);
  if (way === 1 || way === -1) return { key: r.text(key), position: nearest(list, way, first) };
  if (way !== 0 && way !== 2) return null;
  if (cut.kind === "braces") return { key: r.text(key), position: (k) => `_xlfn.XMATCH(${k},${list},${way},${first})` };
  if (plain(r.typed(key))) return null;
  return { key: r.text(key), position: itself(list, lengthOf(cut) === lengthOf(source), way, first, r) };
}

const asLong = (a: Source, b: Source): boolean => isLine(a) && lengthOf(a) === lengthOf(b);

export const xmatch: Rule = (call, r) => {
  const search = searchOf(call, r, 2);
  const k = r.name();
  return search === null ? null : `_xlfn.LET(${k},${search.key},${search.position(k)})`;
};

/** The value itself looked for in a list the formula works out, (A2:A9="x")*(B2:B9="y"), and the one beside it. */
function inWorkedOut(call: CallNode, r: Rewriting, table: FormulaNode, result: FormulaNode): string | null {
  const [key, , , none] = call.args;
  const [way, first] = [given(call, 4, 0, r), given(call, 5, 1, r)];
  if (key == null || r.many(key) || severalOf(call, r, true) !== null || way !== 0 || (first !== 1 && first !== -1))
    return r.refuse("XLOOKUP over a list the formula works out: write INDEX and MATCH in its place");
  const p = r.name();
  const missing = none == null ? p : r.text(none);
  const from = r.source(result) === null ? r.text(result) : r.list(r.source(result) as Source);
  return `_xlfn.LET(${p},_xlfn.XMATCH(${r.text(key)},${r.text(table)},0,${first}),IF(ISNA(${p}),${missing},INDEX(${from},${p})))`;
}

/** Of cells wider than the list searched is long, the whole row or column beside the one found, by its number there. */
function lineOf(gives: Source, list: Source): ((p: string) => string) | null {
  if (gives.kind !== "cells" || list.kind !== "cells") return null;
  const [g, l] = [gives.range, list.range];
  if (l.left === l.right && g.bottom - g.top === l.bottom - l.top) return (p) => `${p},0`;
  return l.top === l.bottom && g.right - g.left === l.right - l.left ? (p) => `0,${p}` : null;
}

/** That row or column, with no name for its number: the engine gives #VALUE! for a line out of LET or IF. */
function wholeLine(call: CallNode, r: Rewriting, gives: string, line: (p: string) => string): string | null {
  const [key, table, , none] = call.args;
  if (key == null || table == null || none != null || r.many(key))
    return r.refuse("XLOOKUP that gives several cells, for several values or with a value for none: give it one column to return from");
  const [way, first] = [given(call, 4, 0, r), given(call, 5, 1, r)];
  const at = searchOf(call, r, 4)?.position(`(${r.text(key)})`) ?? (way === null || first === null ? null : `_xlfn.XMATCH(${r.text(key)},${r.text(table)},${way},${first})`);
  return at === null ? null : `INDEX(${gives},${line(at)})`;
}

/** The value beside the one found, or the row or column of them; the call as it stands where the two do not match. */
export const xlookup: Rule = (call, r) => {
  const [, table, result, none] = call.args;
  if (table != null && result != null && r.source(table) === null && severalOf(table, r, true) !== null)
    return inWorkedOut(call, r, table, result);
  const [list, gives] = [table, result].map((n) => (n == null ? null : r.source(n)));
  if (list == null || gives == null) return null;
  const line = asLong(gives, list) ? null : lineOf(gives, list);
  if (line !== null) return wholeLine(call, r, r.list(gives), line);
  if (!asLong(gives, list)) return null;
  const search = searchOf(call, r, 4);
  if (search === null) return null;
  const [k, p] = [r.name(), r.name()];
  // An error looked for comes out as it is; the value for none is for a value the list has not.
  const missing = none == null ? p : `IF(ISNA(${k}),${k},${r.text(none)})`;
  return `_xlfn.LET(${k},${search.key},${p},${search.position(k)},IF(ISNA(${p}),${missing},INDEX(${r.list(gives)},${p})))`;
};
