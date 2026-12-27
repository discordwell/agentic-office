// Lines that stand under one another as a label and one figure each, "Rope: £250" or with a tab between, as the rows of
// a table: what they add up to and what one of them says of the others is read as a table's.
import type { Place } from "./places.ts";
import { figureOf } from "./products.ts";

/** Lines from which on they are a list of figures. */
const FEW = 3;
/** A label of a few words, then its figures alone. */
const LINE = /^(?<label>[^\t:]{2,60}?)(?::\s+|\s*\t+\s*)(?<rest>\S.*)$/u;
/** The same with a blank between, as a tab reads in a Word text: one amount of money at the end. */
const MONEY = /^(?<label>[^\t:.;!?]{2,60}?)\s+(?<rest>(?:[-–−]\s?)?(?:[£$€]\s?\d[\d.,\u00A0\u202F]*|\d[\d.,\u00A0\u202F]*\s?€))$/u;
/** A length of time in words. */
const LASTS = /^\d{1,3}(?:[.,]\d+)? ?(?:hours?|minutes?|minuten|stunden?|heures?)(?:,? (?:and )?\d{1,2} ?(?:minutes?|minuten|min\.?))?$/iu;

function cellsOf(p: Place): string[] | null {
  if (p.cells !== undefined || (p.kind !== "line" && p.kind !== "head")) return null;
  const m = LINE.exec(p.text.trim()) ?? MONEY.exec(p.text.trim());
  const rest = (m?.groups?.["rest"] ?? "").split(/\s*\t+\s*/u);
  return m === null || !/\p{L}/u.test(m.groups?.["label"] ?? "") || rest.length > 4 || rest.some((c) => figureOf(c) === null && !LASTS.test(c)) ? null : [m.groups?.["label"] ?? "", ...rest];
}

/** Each run of such lines as rows of one table, by the id of its first line; blank lines part none. */
export function lineRows(places: readonly Place[]): Place[] {
  const out: Place[] = [];
  let run: Place[] = [];
  const close = (): void => {
    if (run.length >= FEW) out.push(...run);
    run = [];
  };
  for (const p of places) {
    const cells = cellsOf(p);
    if (cells === null) {
      if (p.text.trim() !== "") close();
      continue;
    }
    if (run[0] !== undefined && run[0].cells?.length !== cells.length) close();
    run.push({ ...p, cells, table: `lines ${run[0]?.id ?? p.id}` });
  }
  close();
  return out;
}

/** The rows of `after` in the tables of `before`, where a line put in or taken out at the top gave its run another name. */
export function sameRuns(before: readonly Place[], after: readonly Place[]): Place[] {
  const of = new Map(before.map((p) => [p.id, p.table]));
  const names = new Map([...Map.groupBy(after, (p) => p.table)].map(([name, rows]) => [name, rows.flatMap((r) => of.get(r.id) ?? [])[0] ?? name] as const));
  return after.map((p) => { const table = names.get(p.table); return table === undefined ? p : { ...p, table }; });
}
