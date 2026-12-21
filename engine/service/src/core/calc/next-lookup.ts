// XMATCH and XLOOKUP of the nearest value as Excel searches: over the list down to its last filled cell, a number only
// among its numbers. IronCalc 0.9.1 takes an empty cell for 0 there and a text for more than any number. A number over
// 1 divided by TRUE is itself and over FALSE an error, which the engine's search for the next smaller passes over; the
// next larger is the next smaller of the numbers' opposites.
import type { Rewriting, Rule } from "./rewriting.ts";
import { heightOf, isLine, lengthOf, numberOf, widthOf, type CallNode, type Source } from "./sources.ts";

/** The position of the value looked for or of its next, or null where the call is no nearest match over cells. */
function position(call: CallNode, r: Rewriting, mode: number, search: number): string | null {
  const [key, table] = call.args;
  if (key == null || table == null || r.many(key)) return null;
  const way = call.args[mode];
  const next = way == null ? 0 : numberOf(way, r.t);
  const from = call.args[search];
  const first = from == null ? 1 : numberOf(from, r.t);
  const source = r.source(table);
  if (source === null || !isLine(source) || (next !== 1 && next !== -1)) return null;
  if (first !== 1 && first !== -1) return null;
  const list = r.list(r.places.cut(source, heightOf(source) >= widthOf(source) ? "down" : "across"));
  const k = r.name();
  const [value, sign] = next === 1 ? [`-${k}`, "-"] : [k, ""];
  const numbers = `_xlfn.XMATCH(${value},${sign}${list}/(${list}<""),-1,${first})`;
  return `_xlfn.LET(${k},${r.text(key)},IF(ISTEXT(${k}),_xlfn.XMATCH(${k},${list},${next},${first}),${numbers}))`;
}

const asLong = (a: Source, b: Source): boolean => isLine(a) && lengthOf(a) === lengthOf(b);

export const xmatch: Rule = (call, r) => position(call, r, 2, 3);

/** The value beside the one found; the call as it stands where it gives more than one cell. */
export const xlookup: Rule = (call, r) => {
  const [, table, given, none] = call.args;
  const [list, gives] = [table, given].map((n) => (n == null ? null : r.source(n)));
  if (list == null || gives == null || !asLong(gives, list)) return null;
  const at = position(call, r, 4, 5);
  if (at === null) return null;
  const p = r.name();
  const missing = none == null ? p : r.text(none);
  return `_xlfn.LET(${p},${at},IF(ISNA(${p}),${missing},INDEX(${r.list(gives)},${p})))`;
};
