// Why an exact look-up finds nothing, where its key is a cell with a value typed in it and its list holds no such
// value: a save took the row out, as of two rows for one customer, or it never was there. The formula is right then,
// and what has to change is the key, to that of the row that stayed. VLOOKUP, XLOOKUP and MATCH down a list.
import { formatA1, type CellAt } from "@agentic-office/types";
import { literalValue, Places } from "../../core/calc/sources.ts";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { shownText } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";

export interface LostRow {
  /** The cell that holds the key, with its sheet's name, and what it holds. */
  readonly sheet: string;
  readonly cell: string;
  readonly key: string;
  /** The list's sheet and its cells, and the row that is gone from it in words, null for one it never held. */
  readonly list: string;
  readonly cells: string;
  readonly row: string | null;
  /** The one row left with the same name in it; null for none, or for several. */
  readonly stays: { readonly key: string; readonly row: string } | null;
}

/** Where each look-up says whether it takes the value itself alone. */
const WAYS: ReadonlyMap<string, number> = new Map([
  ["VLOOKUP", 3],
  ["MATCH", 2],
  ["XLOOKUP", 4],
]);
/** Of a row said in words: its first cells. */
const CELLS = 4;

const shown = (c: CellModel | undefined, m: WorkbookModel): string => (c === undefined ? "" : shownText(c, m).shown.trim());
const fold = (s: string): string => s.normalize("NFKC").toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");
const wordsOf = (s: SheetModel, row: number, m: WorkbookModel): string =>
  s.cells.row(row).map((c) => shown(c, m)).filter((t) => t !== "").slice(0, CELLS).join(" | ");

/** Each exact look-up of a formula: the expressions of its key and of its list. */
function lookupsIn(n: FormulaNode, t: Tokens): (readonly [FormulaNode, FormulaNode])[] {
  const [args, name] = n.kind === "call" ? [n.args, functionName(n.name)] : [[], ""];
  const [key, list] = args;
  const inside = args.flatMap((a) => (a === null ? [] : lookupsIn(a, t)));
  const way = args[WAYS.get(name) ?? args.length];
  const value = way == null ? null : literalValue(way, t);
  const none = value?.kind === "bool" ? !value.b : value?.kind === "number" && value.n === 0;
  const exact = way === undefined ? name === "XLOOKUP" : way === null || none;
  return WAYS.has(name) && exact && key != null && list != null ? [[key, list], ...inside] : inside;
}

/** The row's own name: its first words beside the key. */
const nameIn = (s: SheetModel, row: number, key: number, m: WorkbookModel): { readonly col: number; readonly text: string } | null => {
  const c = s.cells.row(row).find((x) => x.at.col !== key && /\p{L}{2}/u.test(shown(x, m)));
  return c === undefined ? null : { col: c.at.col, text: fold(shown(c, m)) };
};

/** What the look-up of the formula at `at` in `after` does not find, by the rows `before` held; null for any other error. */
export function lostRow(before: WorkbookModel, after: WorkbookModel, at: CellAt): LostRow | null {
  const stored = after.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col)?.formula?.stored;
  const read = stored === undefined ? null : tokenizeFormula(stored);
  const root = read?.ok === true ? expressionOf(read.tokens) : null;
  if (read?.ok !== true || root === null) return null;
  const places = new Places(after);
  for (const [k, l] of lookupsIn(root, read.tokens)) {
    const [from, range] = [places.range(k, read.tokens, at), places.range(l, read.tokens, at)];
    if (from === null || range === null || range.bottom === range.top) continue;
    const cell = places.cell(from);
    const key = cell === null || cell.formula !== null ? "" : shown(cell, after);
    const [was, is] = [before, after].map((m) => m.sheets.find((s) => s.key === range.sheet));
    if (key === "" || was === undefined || is === undefined) continue;
    const col = range.left;
    const has = (s: SheetModel, m: WorkbookModel): number[] =>
      s.cells.rowNumbers().filter((r) => fold(shown(s.cells.get(r, col), m)) === fold(key));
    const [gone] = has(was, before);
    if (has(is, after).some((r) => r >= range.top && r <= range.bottom)) continue;
    const name = gone === undefined ? null : nameIn(was, gone, col, before);
    const alike = is.cells.rowNumbers().filter((r) => name !== null && r >= range.top && r <= range.bottom && fold(shown(is.cells.get(r, name.col), after)) === name.text);
    const [stays] = alike;
    const other = stays === undefined || alike.length > 1 ? "" : shown(is.cells.get(stays, col), after);
    return {
      sheet: after.sheets.find((s) => s.key === from.sheet)?.name ?? "",
      cell: formatA1({ top: from.top, bottom: from.top, left: from.left, right: from.left }, null),
      ...{ key, list: is.name, row: gone === undefined ? null : wordsOf(was, gone, before) },
      cells: formatA1({ top: range.top, bottom: range.bottom, left: col, right: col }, null),
      stays: stays === undefined || other === "" ? null : { key: other, row: wordsOf(is, stays, after) },
    };
  }
  return null;
}
