// Why a formula of a file given back has no value: its time ended, or it is one that is left for Excel.
import type { RecalcFacts } from "@agentic-office/contracts";
import type { Note, Reason } from "../types.ts";
import { addressOf } from "./address.ts";
import { sentence } from "./said.ts";
import type { BookChange } from "./types.ts";

/** The formulas' time where the caller sets none. */
export const LIMIT_MS = 20_000;

/** Why a formula with no value has none, by its cell, "Hires!E7". */
export function whyEmpty(all: readonly RecalcFacts[], limitMs: number): (cell: string) => Reason {
  const own = new Map<string, Reason>();
  let rest: Reason = { code: "not_computed", said: "It was not worked out here: Excel does as it opens the file." };
  for (const recalc of all) {
    if (recalc.ran) {
      for (const c of recalc.notComputed) own.set(c.at, { code: c.why, said: sentence(c.detail) });
      for (const c of recalc.newErrors) if (c.error === "circular") own.set(c.at, { code: "circular", said: "It reads itself, by way of the cells it reads: Excel gives it no value." });
    } else if (recalc.why === "deadline") rest = { code: "deadline", said: `The formulas had ${limitMs} ms, which ended before this one was worked out: a larger \`limitMs\` gives them more.` };
    else rest = { code: recalc.why, said: "The workbook's formulas could not be worked out here: Excel does as it opens the file." };
  }
  return (cell) => own.get(cell) ?? rest;
}

/** The change with why a formula of its cells has no value, where one has none. */
export function withReason<C extends Omit<BookChange, "empty">>(c: C, why: (cell: string) => Reason): C & Pick<BookChange, "empty"> {
  const none = c.part === "cells" ? c.holds.find((h) => h.formula !== null && h.value === null) : undefined;
  return none === undefined ? c : { ...c, empty: why(addressOf(none.sheet, none.cell)) };
}

/** A note for each reason why formulas of a join have no value, with how many they are and the first of them. */
export function emptyNotes(recalc: RecalcFacts | null, limitMs: number): Note[] {
  if (recalc === null) return [];
  const why = whyEmpty([recalc], limitMs);
  const said = (n: number, { code, said }: Reason, line: string | null): Note => ({ code, line, said: `${n === 1 ? "One formula that reads" : `${n} formulas that read`} changes of both sides ${n === 1 ? "has" : "have"} no value. ${said}` });
  if (!recalc.ran) return recalc.blanked === 0 ? [] : [said(recalc.blanked, why(""), null)];
  return [...Map.groupBy(recalc.notComputed, (c) => c.why).values()].flatMap((cells) => { const [first] = cells; return first === undefined ? [] : [said(cells.length, why(first.at), first.at)]; });
}
