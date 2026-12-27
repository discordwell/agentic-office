// MATCH, LOOKUP, VLOOKUP and HLOOKUP handed to the engine as Excel searches. Excel passes over an empty cell and a
// cell of another kind than the value it looks for, takes the last of equal values, compares numbers to the last bit
// and reads an empty cell it looks for as 0. IronCalc 0.9.1 reads an empty cell of the list as 0 or as no text, puts a
// text after every number, stops at the first equal value it meets and compares 15 digits, so over A2:A50 with four
// rows filled the nearest value below was the last empty row's. The engine is handed the position XMATCH gives of the
// last cell of the value's own kind that is not past it, and INDEX of the answer there.
import type { RangeAt } from "@agentic-office/types";
import { functionName } from "../formula/index.ts";
import type { SheetModel } from "../sml/index.ts";
import { LookupReader, type Lookup, type LookupFunction, type Way } from "./lookups.ts";
import type { Rewriting, Rule } from "./rewriting.ts";
import { lengthOf, literalValue, numberOf } from "./sources.ts";

/** Any difference of two doubles times this is one the engine's comparison of 15 digits tells from 0. */
const FULL = "1E+30";

/** The last position a condition over the list holds at: 1 where it holds, 0 or an error where it does not. */
const lastWhere = (condition: string): string => `_xlfn.XMATCH(1,${condition},0,-1)`;

/** The position of the number `k`, or of the nearest: an empty cell, a text and a truth value are not below "". */
function numberAt(way: Way, list: string, k: string, one: boolean): string {
  if (way !== "exact")
    return lastWhere(`(${list}<"")*((${list}-${k})*${FULL}${way === "below" ? "<=" : ">="}0)`);
  const first = `MATCH(${k},${list},0)`;
  if (one) return first;
  // MATCH takes two numbers under 1 a hair apart for equal; Excel does not.
  const same = `_xlfn.XMATCH(1,(${list}<"")*((${list}-${k})*${FULL}=0),0)`;
  return `IF((INDEX(${list},${first})-${k})*${FULL}=0,${first},${same})`;
}

/** Cells of a list that hold typed numbers in order one by one, and how many cells of the list stand before them. */
interface Steps {
  readonly range: RangeAt;
  readonly before: number;
}

/**
 * The line's steps, where its numbers are typed, stand together and each differs from the one before in 15 digits:
 * the engine's own search by halves is right over those, and quick over thousands. Null for any other line.
 */
function stepsOf(sheet: SheetModel, r: RangeAt, way: Way): Steps | null {
  const down = r.left === r.right;
  const [first, last] = down ? [r.top, r.bottom] : [r.left, r.right];
  let [from, to, previous] = [0, 0, 0];
  for (let i = first; i <= last; i++) {
    const c = down ? sheet.cells.get(i, r.left) : sheet.cells.get(r.top, i);
    if (c !== undefined && c.formula !== null) return null;
    if (c?.cached?.kind !== "number") continue;
    const n = Number(c.cached.n.toPrecision(15));
    if (from === 0) from = i;
    else if (i !== to + 1 || !(way === "below" ? n > previous : n < previous)) return null;
    [to, previous] = [i, n];
  }
  if (to === from) return null;
  const range = down ? { ...r, top: from, bottom: to } : { ...r, left: from, right: to };
  return { range, before: from - first };
}

/** The position of the text `k`, or of the nearest: an empty cell equals 0, and a text does not. */
function textAt(way: Way, list: string, k: string): string {
  if (way === "exact") return `MATCH(${k},${list},0)`;
  const texts = `(${list}>="")*(${list}<>0)*(${list}<FALSE)`;
  return lastWhere(`${texts}*(${list}${way === "below" ? "<=" : ">="}${k})`);
}

/** The lookups of one workbook, each line's steps read once. */
export class LookupRules {
  readonly #reader: LookupReader;
  readonly #steps = new Map<string, Steps | null>();

  constructor(reader: LookupReader) {
    this.#reader = reader;
  }

  /** MATCH, LOOKUP, VLOOKUP or HLOOKUP of one value over a list ao can place. */
  readonly rule: Rule = (call, r) => {
    const l = this.#reader.lookup(call, functionName(call.name) as LookupFunction, r.t, r.at);
    if (l !== null && l.last !== null && l.gives !== null) return `INDEX(${r.list(l.gives)},${lastWhere(`(1/(${r.text(l.last)})<=1)*1`)})`;
    const last = call.args.at(-1);
    if (l === null || l.many || l.source === null || l.line === null) return null;
    if (l.way === null && (l.fn === "MATCH" || last == null)) return null;
    if (l.fn === "LOOKUP" && l.gives === null) return null;
    if (lengthOf(l.line) === 1 && l.way !== "exact") return null;
    if (l.way !== null) return answer(l, this.#position(l, l.way, r), r);
    const [nearest, itself] = [this.#position(l, "below", r), this.#position(l, "exact", r)];
    return last == null ? null : answer(l, `IF(${r.text(last)},${nearest},${itself})`, r);
  };

  /** Where the value stands in the list, by its kind; an error it is, as it is. */
  #position(l: Lookup, way: Way, r: Rewriting): string {
    if (l.line === null) return "NA()";
    const [list, one] = [r.list(l.line), lengthOf(l.line) === 1];
    const known = literalValue(l.key, r.t);
    const text = r.text(l.key);
    const number = (k: string): string =>
      this.#stepAt(l, way, k, r) ?? numberAt(way, list, k, one);
    if (known?.kind === "number") return number(`(${text})`);
    if (known?.kind === "text") return textAt(way, list, text);
    const [given, k] = [r.name(), r.name()];
    const truth = way === "exact" ? `MATCH(${k},${list},0)` : "NA()";
    const kinds = `IF(ISTEXT(${k}),${textAt(way, list, k)},IF(ISLOGICAL(${k}),${truth},${number(k)}))`;
    return `_xlfn.LET(${given},${text},${k},IF(ISBLANK(${given}),0,${given}),IF(ISERROR(${k}),${k},${kinds}))`;
  }

  /** The nearest step's position, by the engine's own search and one back where the step is past it by a hair. */
  #stepAt(l: Lookup, way: Way, k: string, r: Rewriting): string | null {
    const line = l.line?.kind === "cells" ? l.line.range : null;
    const sheet = r.places.model.sheets.find((s) => s.key === line?.sheet);
    if (way === "exact" || line === null || sheet === undefined) return null;
    const key = `${way} ${r.area(line)}`;
    let steps = this.#steps.get(key);
    if (steps === undefined) this.#steps.set(key, (steps = stepsOf(sheet, line, way)));
    if (steps === null) return null;
    const list = r.area(steps.range);
    const [p, q] = [r.name(), r.name()];
    const past = `((INDEX(${list},${p})-${k})*${FULL}${way === "below" ? ">" : "<"}0)`;
    const found = `MATCH(${k},${list},${way === "below" ? "1" : "-1"})`;
    return `_xlfn.LET(${p},${found},${q},${p}-${past},IF(${q}=0,NA(),${q}+${steps.before}))`;
  }
}

/** What the lookup gives for the position found. */
function answer(l: Lookup, at: string, r: Rewriting): string | null {
  if (l.fn === "MATCH") return at;
  if (l.fn === "LOOKUP") return l.gives === null ? null : `INDEX(${r.list(l.gives)},${at})`;
  const line = l.node.args[2];
  if (line == null || l.source === null) return null;
  const table = r.list(l.source);
  const n = numberOf(line, r.t);
  const nth = n === null ? r.name() : r.text(line);
  const index = l.fn === "VLOOKUP" ? `INDEX(${table},${at},${nth})` : `INDEX(${table},${nth},${at})`;
  if (n !== null) return n >= 1 ? index : "#VALUE!";
  return `_xlfn.LET(${nth},${r.text(line)},IF(${nth}<1,#VALUE!,${index}))`;
}
