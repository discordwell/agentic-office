// A percent of a label that a formula takes for a whole number: "VAT at 20%" and `=D9*20`, twenty times the sum where a
// fifth of it was asked for; and a cell that holds one so, 5 under "Discount %", which `=D2*(1-G2)` takes for five times
// the whole. Points of a hundred are right so, a share of 0.85 times the 20 that "Attendance, 20%" gives.
import { formatA1, type CellAt, type RangeAt, type SheetKey } from "@agentic-office/types";
import { childrenOf, inner, literalValue, Places } from "../../core/calc/index.ts";
import type { FormulaNode, Tokens } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { treesIn } from "./book-lookups.ts";
import { cut, type Finding } from "./things.ts";

/** Percents of one or less are no sure slip: `*1` and "1%" are seldom about each other. */
const LEAST = 1;

const textAt = (s: SheetModel, row: number, col: number): string => {
  const c = s.cells.get(row, col);
  return c?.input.kind === "text" && c.formula === null ? c.input.s.trim() : "";
};
/** What a cell is called: the nearest words left of it in its row, and those over its column. */
function labelsOf(s: SheetModel, { row, col }: CellAt): string[] {
  const left = Array.from({ length: col - 1 }, (_, k) => textAt(s, row, col - 1 - k)).find((w) => w !== "");
  const over = Array.from({ length: Math.min(row - 1, 200) }, (_, k) => textAt(s, row - 1 - k, col)).find((w) => w !== "");
  return [left, over].flatMap((w) => w ?? []);
}

/** The whole numbers a formula multiplies by, alone or put to one: `*20`, `*(1+20)`. */
function factors(root: FormulaNode, t: Tokens): number[] {
  const number = (n: FormulaNode): number | null => { const v = literalValue(inner(n), t); return v?.kind === "number" ? v.n : null; };
  const out: number[] = [];
  const side = (n: FormulaNode): void => {
    const own = number(n);
    const x = inner(n);
    if (own !== null) out.push(own);
    else if (x.kind === "binary" && (x.op === "+" || x.op === "-") && number(x.left) === 1) { const more = number(x.right); if (more !== null) out.push(more); }
  };
  const walk = (n: FormulaNode): void => {
    if (n.kind === "binary" && n.op === "*") [n.left, n.right].forEach(side);
    childrenOf(n).forEach(walk);
  };
  walk(root);
  return out;
}

/** Whether a formula reads a figure that may be a share, one or less, or a cell that shows a percent. */
function readsShare(model: WorkbookModel, sheets: ReadonlyMap<SheetKey, SheetModel>, cell: CellModel): boolean {
  return (cell.formula?.refs ?? []).some((r) => {
    if (r.kind !== "cell" && r.kind !== "range") return true;
    const c = sheets.get(r.sheet ?? cell.at.sheet)?.cells.get(r.range.top, r.range.left);
    const v = c === undefined ? null : valueOf(c);
    return (v?.kind === "number" && Math.abs(v.n) <= 1) || (c !== undefined && formatKind(model.styles.xf(c.xf)?.code ?? "General") === "percent");
  });
}

/** The cells that a formula takes off one, or puts to one, and multiplies by: G2 of `*(1-G2)`. */
function partsOfOne(root: FormulaNode, t: Tokens, places: Places, at: CellAt): RangeAt[] {
  const out: RangeAt[] = [];
  const side = (n: FormulaNode): void => {
    const x = inner(n);
    const one = x.kind === "binary" && (x.op === "-" || x.op === "+") ? literalValue(inner(x.left), t) : null;
    const cell = x.kind === "binary" && one?.kind === "number" && one.n === 1 ? places.range(inner(x.right), t, at) : null;
    if (cell !== null && cell.top === cell.bottom && cell.left === cell.right) out.push(cell);
  };
  const walk = (n: FormulaNode): void => {
    if (n.kind === "binary" && (n.op === "*" || n.op === "/")) [n.left, n.right].forEach(side);
    childrenOf(n).forEach(walk);
  };
  walk(root);
  return out;
}
const PERCENT = /%|(?<!\p{L})(?:percent|per cent|pct|prozent|pour ?cent|procent|prosent)(?!\p{L})/iu;

/** Cells of whole percents, typed as numbers without a percent format, that new formulas take for shares. */
function wholeShares(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const found = treesIn(model, /[*/]/u).filter(({ cell }) => isNew(cell)).flatMap(({ cell, root, t }) =>
    partsOfOne(root, t, places, cell.at).flatMap((r) => {
      const [held, sheet] = [places.cell(r), sheets.get(r.sheet)];
      const n = held?.formula === null && held.input.kind === "number" ? held.input.n : 0;
      if (held === null || sheet === undefined || n <= LEAST || formatKind(model.styles.xf(held.xf)?.code ?? "General") === "percent") return [];
      const label = labelsOf(sheet, held.at).find((w) => PERCENT.test(w));
      return label === undefined ? [] : [{ cell, held, sheet, n, label }];
    }),
  );
  return [...Map.groupBy(found, (f) => `${f.cell.at.sheet} ${f.cell.at.col} ${f.label}`)].flatMap(([key, all]): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { cell, held, sheet, n, label } = first;
    const at = `${formatA1({ top: held.at.row, bottom: held.at.row, left: held.at.col, right: held.at.col }, null)}${sheet.key === cell.at.sheet ? "" : ` of "${sheet.name}"`}`;
    return [
      {
        ...{ key: `percent times ${key}`, at: cellsOn(sheets.get(cell.at.sheet)?.name ?? "", [...new Set(all.map((f) => f.cell.at))]), rank: 1 as const },
        seen: `\`=${cell.formula?.stored ?? ""}\` takes ${at} for a share of 1, and it holds ${n}, a whole number under "${cut(label, 40)}": ${n} is ${n * 100}% there`,
        fix: `Divide it by 100 in the formula, or write the column as shares with a percent format, ${Number((n / 100).toPrecision(12))} for ${n}%`,
      },
    ];
  });
}

export function percentTimes(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  // Whoever divides by a hundred, there or further on, has it right.
  const divided = new Set(treesIn(model, /\/\s*100(?!\d)|0?\.01(?!\d)/u, () => true).map(({ cell }) => cell.at.sheet));
  const found = treesIn(model, /\*/u, isNew).flatMap(({ cell, cells, root, t }) => {
    const sheet = sheets.get(cell.at.sheet);
    if (sheet === undefined || divided.has(sheet.key) || (cell.formula?.stored ?? "").includes("%") || readsShare(model, sheets, cell)) return [];
    return factors(root, t).flatMap((n) => {
      if (n <= LEAST) return [];
      const label = labelsOf(sheet, cell.at).find((w) => [...w.matchAll(/(?<![\d.,])(\d+(?:[.,]\d+)?)\s?(?:%|per ?cent\b)/giu)].some((m) => Number(m[1]?.replace(",", ".")) === n));
      return label === undefined ? [] : [{ cell, cells, sheet, n, label }];
    });
  });
  const typed = [...Map.groupBy(found, (f) => `${f.sheet.name} ${f.n} ${f.label}`)].flatMap(([key, all]): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { cell, sheet, n, label } = first;
    return [
      {
        ...{ key: `percent times ${key}`, at: cellsOn(sheet.name, [...new Set(all.flatMap((f) => f.cells.map((c) => c.at)))]), rank: 1 as const },
        seen: `\`=${cell.formula?.stored ?? ""}\` multiplies by ${n}, where "${cut(label, 40)}" says ${n}%: the result is a hundred times too large`,
        fix: `Write ${n}% there, or ${Number((n / 100).toPrecision(12))}`,
      },
    ];
  });
  return [...typed, ...wholeShares(model, isNew, cellsOn)];
}
