// Arguments left out in the middle of a call, SORT(A2:A9,,-1), for which Excel takes a value of its own and IronCalc
// 0.9.1 an empty one: SORT gives #VALUE! and TAKE #CALC!. The engine is handed Excel's. And FORMULATEXT, which would
// say a formula as the engine is handed it: it is handed the words of the file's own.
import { functionName } from "../formula/index.ts";
import type { Rule } from "./rewriting.ts";

/** What Excel takes for the second argument, given the text of the first. */
const TAKEN: ReadonlyMap<string, (list: string) => string> = new Map<string, (list: string) => string>([
  ["SORT", () => "1"],
  ["TAKE", (list) => `ROWS(${list})`],
  ["EXPAND", (list) => `ROWS(${list})`],
]);

const filledIn: Rule = (call, r) => {
  const [list, left, ...more] = call.args;
  const taken = TAKEN.get(functionName(call.name));
  if (taken === undefined || list == null || left !== null || more.every((a) => a === null)) return null;
  const own = r.text(list);
  return `${call.name}(${[own, taken(own), ...more.map((a) => (a === null ? "" : r.text(a)))].join(",")})`;
};

/** Whether a made address names cells: the engine says so of any. */
const ofMade: Rule = (call, r) => (/\b(?:INDIRECT|OFFSET)\s*\(/iu.test(r.written(call, new Map())) ? r.refuse("ISREF of an address a formula makes") : null);

/** `isAbroad`: another country's Excel says a formula with the functions' names there. */
const formulaText = (isAbroad: boolean): Rule => (call, r) => {
  const [of] = call.args;
  const s = of == null ? null : r.source(of);
  if (s?.kind !== "cells") return null;
  const c = r.places.cell(s.range);
  if (c?.input.kind !== "formula") return "NA()";
  return isAbroad ? r.refuse("it says the words of a formula, which another country's Excel says in its own") : `"${c.input.text.replaceAll('"', '""')}"`;
};

export const leftOutRules = (isAbroad: boolean): readonly (readonly [string, Rule])[] => [...[...TAKEN.keys()].map((fn) => [fn, filledIn] as const), ["FORMULATEXT", formulaText(isAbroad)], ["ISREF", ofMade]];
