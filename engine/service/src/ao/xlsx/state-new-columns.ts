// The looks of a new column of a sheet's block beside a column whose cells' looks go with its own words, which the insert
// copies as Excel does: Jetty and Pontoon each in a fill of its own say nothing of the berth put in beside them. A new
// cell takes the look of its row's nearest cell that shows no state, or, where it says a word of that column itself,
// that word's look. Rows wholly in their state's colour keep it across the new column (contracts/states besideState).
import { besideState, wordOf, type StateColumn } from "@agentic-office/contracts/states";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { grown } from "./new-looks.ts";
import { cellKey } from "./sheet.ts";
import { placeSaid, type States } from "./state-columns.ts";
import { PLAIN, type Dress } from "./state-dress.ts";
import { wordsOf } from "./typed-words.ts";

type Look = Extract<SheetEdit, { kind: "look" }>;
type Insert = Extract<SheetEdit, { kind: "insert" }>;

/** The words the save types in the new cells of `e`, by column and row, as their lines number them. */
function typedIn(e: Insert, edits: readonly SheetEdit[]): Map<string, string> {
  const out = new Map<string, string>();
  for (const s of edits) {
    if (s.kind !== "set" || s.under?.axis !== "cols" || s.under.after !== e.after) continue;
    const [a, words] = [parseA1(s.at), wordsOf(s.value)];
    if (a.ok && words !== null) out.set(cellKey(a.range.top, a.range.left), wordOf(words));
  }
  return out;
}

/** The look new cells take, and why, in the receipt's words. */
interface Taken {
  readonly target: Partial<Dress>;
  readonly why: string;
}

const targetOf = (d: Dress, col: StateColumn): Partial<Dress> => {
  const { fill, ...words } = d;
  return { ...(col.fill ? { fill } : {}), ...(col.words ? words : {}) };
};

/** The looks the columns `edits` insert in the block take, a range for each run of rows in one look. */
export function columnLooks(s: States, edits: readonly SheetEdit[]): Look[] {
  const { left, right, data } = s.block;
  return edits.flatMap((e): Look[] => {
    if (e.kind !== "insert" || e.axis !== "cols" || e.after < left || e.after > right) return [];
    const k = e.after - left;
    const by = besideState(s.columns, k, 1);
    if (by === null) return [];
    const typed = typedIn(e, edits);
    const letters = cellKey(1, e.after).replace(/\d+$/u, "");
    const dress = (n: number, col: number): Taken => {
      const as = by.own.rows.get(typed.get(cellKey(data.first + n, col)) ?? "");
      if (as !== undefined)
        return { target: targetOf(s.dress(as, k), by.own), why: `as ${placeSaid(s.place(as, k))} has with that word` };
      const target = targetOf(by.plain === null ? PLAIN : s.dress(n, by.plain), by.own);
      return { target, why: `as column ${letters}'s looks go with its own words` };
    };
    return Array.from({ length: e.count }, (_, i) => e.after + 1 + i).flatMap((col): Look[] => {
      const runs: (Taken & { readonly top: number; bottom: number })[] = [];
      for (let n = 0; n <= data.last - data.first; n++) {
        const { target, why } = dress(n, col);
        const last = runs.at(-1);
        if (last?.why === why && JSON.stringify(last.target) === JSON.stringify(target)) last.bottom = data.first + n;
        else runs.push({ top: data.first + n, bottom: data.first + n, target, why });
      }
      return runs.flatMap(({ top, bottom, target, why }): Look[] => {
        const cells = { top, bottom, left: col, right: col };
        const now = grown(cells, linesMoved(edits, e.sheet), { rows: "laid", cols: "new" });
        if (now === null) return [];
        const named = formatA1(cells, null);
        const fill = target.fill === undefined ? "a look of its own" : target.fill === null ? "no fill" : `fill ${target.fill}`;
        const said = `${named} takes ${fill}, ${why}`;
        const range = formatA1(now, null);
        return [{ kind: "look", sheet: e.sheet, target: { range, ...target }, from: { ...e.from, before: "", after: said }, late: true, named }];
      });
    });
  });
}
