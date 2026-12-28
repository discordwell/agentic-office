// A sheet that a change put into a workbook, or one of a workbook that this session made, whose totals are numbers typed
// under the rows they add up, or in a column beside them: right today, and wrong once a figure is corrected, with nothing
// to show it. A person whose own sheets hold such totals is told nothing.
import { resolve } from "node:path";
import { isTotal, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, regionsOf } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { CellAt } from "@agentic-office/types";
import { formatA1 } from "@agentic-office/types";
import { cellsOn } from "@agentic-office/service/ao/found";
import { givenHere, ownCopies } from "./copy-of.ts";
import { givenBooks } from "./given.ts";
import type { BookLook } from "./parts.ts";

/** Rows that a number adds up, from which on it is their total and no chance. */
const ROWS = 3;
/** How far a typed total may be from the sum of its rows: what is left of adding cents. */
const NEAR = 0.005;

/** A number typed as a total, and the first and the last of the rows right above it that it is the sum of; or of the columns, for one beside its figures. */
interface Typed {
  readonly at: CellAt;
  readonly n: number;
  readonly from: number;
  readonly to: number;
  readonly isBeside: boolean;
}
const HEAD = /(?<!\p{L})(?:totals?|sum|in all|overall|gesamt|summe|totalt|suma|razem|totaal|totale)(?!\p{L})/iu;
/** A share or a rate is no sum, whatever its heading adds. */
const RATE = /%|(?<!\p{L})(?:per|rate|share|average|mean)(?!\p{L})/iu;

const amount = (c: CellModel | undefined): number | null => {
  if (c?.input.kind === "number") return c.input.n;
  return c?.cached?.kind === "number" ? c.cached.n : null;
};

function typedIn(sheet: SheetModel): Typed[] {
  if (sheet.kind !== "worksheet" || sheet.state !== "visible") return [];
  return sheet.cells.rowNumbers().flatMap((row) => {
    if (row <= ROWS || !isTotal(sheet, row)) return [];
    // An empty row often parts a list and its total.
    const end = sheet.cells.row(row - 1).some(isFilled) ? row : row - 1;
    return sheet.cells.row(row).flatMap((c): Typed[] => {
      if (c.formula !== null || c.input.kind !== "number" || c.input.n === 0) return [];
      let [sum, from] = [0, end];
      for (let n = amount(sheet.cells.get(from - 1, c.at.col)); n !== null; n = amount(sheet.cells.get(from - 1, c.at.col))) {
        sum += n;
        from--;
      }
      return end - from >= ROWS && Math.abs(sum - c.input.n) <= NEAR ? [{ at: c.at, n: c.input.n, from, to: end - 1, isBeside: false }] : [];
    });
  });
}

/** The columns headed as totals whose typed numbers are, in every row, the sum of the same columns on their left. */
function typedBeside(model: WorkbookModel, sheet: SheetModel): Typed[] {
  if (sheet.kind !== "worksheet" || sheet.state !== "visible") return [];
  return regionsOf(sheet, model).flatMap(({ headerRow, range, data }) => {
    const heads = headerRow === null ? [] : sheet.cells.row(headerRow).filter((c) => c.at.col >= range.left && c.at.col <= range.right && c.input.kind === "text" && HEAD.test(c.input.s) && !RATE.test(c.input.s));
    return heads.flatMap(({ at: { col } }): Typed[] => {
      const cells = sheet.cells.rowNumbers().filter((r) => r >= data.first && r <= data.last).flatMap((r) => sheet.cells.get(r, col) ?? []).filter(isFilled);
      const own = cells.flatMap((c) => (c.formula === null && c.input.kind === "number" ? [{ at: c.at, n: c.input.n }] : []));
      const [one] = own;
      if (one === undefined || own.length < ROWS || own.length < cells.length || new Set(own.map((c) => c.n)).size < ROWS) return [];
      const isSum = (from: number, to: number): boolean =>
        own.every(({ at, n }) => {
          const parts = Array.from({ length: to - from + 1 }, (_, k) => amount(sheet.cells.get(at.row, from + k)));
          return parts.every((x) => x !== null) && Math.abs(parts.reduce((sum: number, x) => sum + (x ?? 0), 0) - n) <= NEAR;
        });
      for (let to = col - 1; to >= range.left + ROWS - 1; to--)
        for (let from = to - ROWS + 1; from >= range.left; from--) if (isSum(from, to)) return own.map((c) => ({ ...c, from, to, isBeside: true }));
      return [];
    });
  });
}
type Find = (model: WorkbookModel, sheet: SheetModel) => Typed[];
/** Each kind by itself: an export with a column of typed totals says nothing of the totals a person writes under a list. */
const KINDS: readonly Find[] = [(_, sheet) => typedIn(sheet), typedBeside];

/** Whether this session made the file: it keeps copies of those that were there, and none of this one. */
function isMadeHere(file: string | null, env: NodeJS.ProcessEnv): boolean {
  if (file === null || ownCopies(env) === null) return false;
  const given = givenHere(env);
  return !given.has(file) && !given.has(resolve(file));
}

export function typedTotals({ was, now, file, env }: BookLook): Finding[] {
  if (was === null && !isMadeHere(file, env)) return [];
  const stood = new Set(was === null ? [] : sheetsNow(was.model, now.model).values());
  const fresh = now.model.sheets.filter((s) => !stood.has(s));
  const has = (find: Find) => (m: WorkbookModel): boolean => m.sheets.some((s) => find(m, s).length > 0);
  const kinds = KINDS.filter((find) => fresh.some((s) => find(now.model, s).length > 0) && !(was !== null && has(find)(was.model)) && !givenBooks(env).some(has(find)));
  const found = fresh.map((sheet) => ({ sheet, typed: kinds.flatMap((find) => find(now.model, sheet)) }));
  return found.flatMap(({ sheet, typed }): Finding[] => {
    const [first] = typed;
    if (first === undefined) return [];
    const { row, col } = first.at;
    const a1 = (top: number, bottom: number, left = col, right = col): string => formatA1({ top, bottom, left, right }, null);
    const one = typed.length === 1;
    const figures = [...(typed.some((t) => !t.isBeside) ? ["rows above"] : []), ...(typed.some((t) => t.isBeside) ? ["figures beside them"] : [])].join(" or the ");
    return [
      {
        key: `typed totals ${sheet.name}`,
        at: cellsOn(sheet.name, typed.map((t) => t.at)),
        seen: `${one ? "the total is a typed number: it stays as it is" : "the totals are typed numbers: they stay as they are"} when one of the ${figures} is corrected`,
        fix: `Have ${one ? "a formula add them" : "formulas add them"} up, \`=SUM(${first.isBeside ? a1(row, row, first.from, first.to) : a1(first.from, first.to)})\` in ${a1(row, row)}, then run ao check on it with --values, which stores what ${one ? "it comes" : "they come"} to`,
        rank: 2,
        typed: typed.map((t) => t.n),
      },
    ];
  });
}
