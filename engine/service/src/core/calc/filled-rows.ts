// Whole columns as the engine is handed them. IronCalc 0.9.1 looks at each of a column's million cells for most of the
// functions that take one, half a second for one MAX(A:A) however short the list is. What an empty cell says nothing to
// is handed the rows down to the last one that holds anything.
import { columnLetters, MAX_ROWS, type SheetKey } from "@agentic-office/types";
import { functionName, refOf, tokenizeFormula, type SheetNames } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { formulasOf } from "./cells.ts";
import { sheetNamesOf } from "./ref-cells.ts";

/** Functions of the numbers or of the filled cells of a range, and from which argument on they take ranges. */
const OF_FILLED: ReadonlyMap<string, number> = new Map([
  ..."AVERAGE AVERAGEA COUNT COUNTA MAX MAXA MIN MINA PRODUCT MEDIAN LARGE SMALL STDEV STDEVA STDEVP STDEVPA STDEV.S STDEV.P VAR VARA VARP VARPA VAR.S VAR.P".split(" ").map((fn): [string, number] => [fn, 0]),
  ["SUBTOTAL", 1],
]);
const MAY_HOLD = new RegExp(`\\b(?:${[...OF_FILLED.keys()].join("|").replaceAll(".", "\\.")})\\s*\\(`, "iu");
/** So many rows past the last filled one cost nothing. */
const FEW = 1000;

export class FilledRows {
  readonly #model: WorkbookModel;
  readonly #names: SheetNames;
  readonly #last = new Map<SheetKey, number>();

  constructor(model: WorkbookModel) {
    this.#model = model;
    this.#names = sheetNamesOf(model);
  }

  /** The last row of the sheet that holds anything; its last row of all where a formula may fill cells further down. */
  #lastOf(key: SheetKey): number {
    const known = this.#last.get(key);
    if (known !== undefined) return known;
    const sheet = this.#model.sheets.find((s) => s.key === key);
    let last = sheet === undefined ? MAX_ROWS : 1;
    for (const r of sheet?.cells.rowNumbers() ?? []) last = Math.max(last, r);
    for (const { formula } of sheet === undefined ? [] : formulasOf(sheet))
      if (formula?.spill != null) last = Math.max(last, formula.storage === "array" ? formula.spill.bottom : MAX_ROWS);
    this.#last.set(key, last);
    return last;
  }

  /** The formula of a cell of the sheet `on`, null for a name's. */
  formula(text: string, on: SheetKey | null): string {
    if (!text.includes(":") || !MAY_HOLD.test(text)) return text;
    const t = tokenizeFormula(text);
    if (!t.ok) return text;
    const list = t.tokens.list.filter((k) => k.kind !== "space");
    /** Each open bracket's function and how many of its arguments are over, the innermost last. */
    const within: { readonly fn: string; arg: number }[] = [];
    let [out, from] = ["", 0];
    for (const [i, k] of list.entries()) {
      const [before, after, inside] = [list[i - 1], list[i + 1], within.at(-1)];
      if (k.kind === "open") within.push({ fn: before?.kind === "func" ? functionName(before.name) : "", arg: 0 });
      else if (k.kind === "close") within.pop();
      else if (k.kind === "comma" && inside !== undefined) inside.arg++;
      if (k.kind !== "ref" || inside === undefined || inside.arg < (OF_FILLED.get(inside.fn) ?? Infinity)) continue;
      if ((before?.kind !== "open" && before?.kind !== "comma") || (after?.kind !== "close" && after?.kind !== "comma")) continue;
      const ref = refOf(k, this.#names);
      const area = ref === null || ref === "unread" ? null : ref.kind === "range" ? ref : ref.kind === "whole_cols" ? { sheet: ref.sheet, range: { top: 1, bottom: MAX_ROWS, left: ref.first, right: ref.last } } : null;
      const sheet = area?.sheet ?? on;
      if (area === null || sheet === null || area.range.bottom < FEW) continue;
      const { top, left, right } = area.range;
      const bottom = Math.max(top, this.#lastOf(sheet));
      if (area.range.bottom - bottom < FEW) continue;
      const cells = k.prefix === null ? k.start : text.lastIndexOf("!", k.end) + 1;
      out += `${text.slice(from, cells)}$${columnLetters(left)}$${top}:$${columnLetters(right)}$${bottom}`;
      from = k.end;
    }
    return from === 0 ? text : out + text.slice(from);
  }
}
