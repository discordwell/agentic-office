// Percentages in a list's total row that are added up, or put to their mean, as the figures beside them are: each is a
// share of its own row's figure, so 50% of 20 and 100% of 200 make no 150%, and no 75% of the 220 either. The total's own
// share is that of the totals.
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { inner, Places, shownValue } from "../../core/calc/index.ts";
import { functionName, type FormulaNode } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { isTotal } from "./book-list-rows.ts";
import { treesIn } from "./book-lookups.ts";
import type { Finding } from "./things.ts";

/** Rows it takes at least. */
const LEAST = 3;
const ADDS = /^\s*SUM\([^(),]*\)\s*$/iu;
const LABEL = /^(?:grand |sub-?)?total\b|^(?:in all|all|overall|gesamt|insgesamt|summe|total\p{L}*|suma|razem|totaal|totalt|totale)\b/iu;

/** The columns of its own row that a cell's formula divides, `=E4/D4`, whatever stands round that for an empty one. */
function sharesOf(places: Places, root: FormulaNode, t: Parameters<Places["range"]>[1], at: CellAt): readonly [number, number] | null {
  const x = inner(root);
  if (x.kind === "call") {
    const name = functionName(x.name);
    const own = name === "IFERROR" ? x.args[0] : name === "IF" ? (x.args.slice(1).find((a) => a != null && inner(a).kind === "binary") ?? null) : null;
    return own == null ? null : sharesOf(places, own, t, at);
  }
  if (x.kind !== "binary" || x.op !== "/") return null;
  const [over, under] = [x.left, x.right].map((n) => places.range(inner(n), t, at));
  const isOwn = (r: RangeAt | null | undefined): r is RangeAt => r != null && r.sheet === at.sheet && r.top === at.row && r.bottom === at.row && r.left === r.right;
  return isOwn(over) && isOwn(under) ? [over.left, under.left] : null;
}

/** `worked`: what formulas without a value come to. */
export function rateTotals(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const found = treesIn(model, /^\s*(?:SUM|AVERAGE)\([^(),]*\)\s*$/iu, isNew).flatMap(({ cells }) => cells).flatMap((cell): Finding[] => {
    const sheet = sheets.get(cell.at.sheet);
    const [ref, more] = cell.formula?.refs ?? [];
    const { row, col } = cell.at;
    if (sheet === undefined || ref?.kind !== "range" || ref.sheet !== null || more !== undefined || !isTotal(sheet, row)) return [];
    const { top, bottom, left, right } = ref.range;
    if (left !== col || right !== col || bottom >= row || bottom - top + 1 < LEAST) return [];
    return lineOf(model, places, sheet, cell, { top, bottom }, cellsOn, worked);
  });
  return found;
}

function lineOf(model: WorkbookModel, places: Places, sheet: SheetModel, cell: CellModel, { top, bottom }: Pick<RangeAt, "top" | "bottom">, cellsOn: (sheet: string, cells: readonly CellAt[]) => string, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const { row, col } = cell.at;
  const over = Array.from({ length: bottom - top + 1 }, (_, k) => sheet.cells.get(top + k, col));
  const own = over.flatMap((c) => c ?? []);
  if (own.length < over.length || own.some((c) => formatKind(model.styles.xf(c.xf)?.code ?? "General") !== "percent" || c.formula === null) || new Set(own.map((c) => c.formula?.relative)).size !== 1) return [];
  const members = new Set(own);
  const [tree] = treesIn(model, /\//u, (c) => members.has(c));
  const shares = tree === undefined ? null : sharesOf(places, tree.root, tree.t, tree.cell.at);
  if (shares === null) return [];
  const a1 = (c: number): string => formatA1({ top: row, bottom: row, left: c, right: c }, null);
  const totals = shares.map((c) => sheet.cells.get(row, c));
  const adds = totals.every((c) => c !== undefined && ADDS.test(c.formula?.stored ?? "") && c.formula?.refs[0]?.kind === "range" && c.formula.refs[0].range.top === top && c.formula.refs[0].range.bottom === bottom);
  const number = (c: CellModel | undefined): number | null => { const v = c === undefined ? null : (worked.get(c) ?? valueOf(c)); return v?.kind === "number" ? v.n : null; };
  const [is, part, whole] = [number(cell), number(totals[0]), number(totals[1])];
  const shown = (n: number): string => shownValue(model, own[0] ?? cell, { kind: "number", n });
  const base = { at: cellsOn(sheet.name, [cell.at]), rank: 1 as const };
  const [first] = shares.map((c) => a1(c));
  // Shares of one figure that every row repeats, as posts of a full week, add up.
  const wholes = new Set(own.map((c) => number(sheet.cells.get(c.at.row, shares[1]))));
  if (wholes.size === 1 && !wholes.has(null)) return [];
  if (/^\s*SUM/iu.test(cell.formula?.stored ?? ""))
    return [
      {
        ...{ key: `rates added ${sheet.name} ${a1(col)}`, ...base },
        seen: `it adds up the ${own.length} percentages over it${is === null ? "" : ` to ${shown(is)}`}: each is a share of its own row's figure, and they make no sum`,
        fix: adds ? `Work it out from the totals beside it, \`=${first ?? ""}/${a1(shares[1])}\`` : "Work it out from the totals of the two columns that the percentages come from",
      },
    ];
  const label = sheet.cells.row(row).find((c) => c.input.kind === "text" && c.formula === null)?.input;
  if (!adds || is === null || part === null || whole === null || whole === 0 || label?.kind !== "text" || !LABEL.test(label.s.trim()) || shown(is) === shown(part / whole)) return [];
  return [
    {
      ...{ key: `rates averaged ${sheet.name} ${a1(col)}`, ...base },
      seen: `in the row "${label.s.trim()}" it gives the mean of the ${own.length} percentages over it, ${shown(is)}, where the totals beside it make ${shown(part / whole)}, ${first ?? ""} of ${a1(shares[1])}: a small row counts in it as much as a large one`,
      fix: `Write \`=${first ?? ""}/${a1(shares[1])}\`, or call it a mean where that is meant`,
    },
  ];
}
