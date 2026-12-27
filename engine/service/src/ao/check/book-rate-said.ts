// A rate that a label gives and its formula does not take: "VAT at 5%" beside `=D13*0.2`, or `=D13*$B$1` where B1 holds
// 20%. One of the two was changed and the other was not. Said only where the label gives one percent and the formula
// takes one rate, which is that percent in no way: not itself, nor put to one, nor taken off one.
import { formatA1, type CellAt } from "@agentic-office/types";
import { childrenOf, inner, literalValue, Places } from "../../core/calc/index.ts";
import type { FormulaNode, Tokens } from "../../core/formula/index.ts";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { treesIn } from "./book-lookups.ts";
import { cut, type Finding } from "./things.ts";

const wordsAt = (s: SheetModel, row: number, col: number): CellModel | null => {
  const c = s.cells.get(row, col);
  return c?.input.kind === "text" && c.formula === null && c.input.s.trim() !== "" ? c : null;
};
/** Rows from a cell up to the heading over it, at most. */
const UP = 200;
/** What a cell is called: the nearest words left of it in its row, and those over its column. */
function labelsOf(s: SheetModel, { row, col }: CellAt): CellModel[] {
  const left = Array.from({ length: col - 1 }, (_, k) => wordsAt(s, row, col - 1 - k)).find((c) => c !== null);
  const over = Array.from({ length: Math.min(row - 1, UP) }, (_, k) => wordsAt(s, row - 1 - k, col)).find((c) => c !== null);
  return [left, over].flatMap((c) => c ?? []);
}
/** A label that is the name of a rate: "VAT at 20%", "Discount (5%)", "20% VAT"; and not "Offer 70% of the price asked". */
const NAMED = /^(?:[^\d%]{2,40}\(?|)(\d+(?:[.,]\d+)?)\s?(?:%|per ?cent)(?:\)?:?| [\p{L} ]{2,20})$/iu;
function percentIn(words: string): number | null {
  const [, n] = NAMED.exec(words.trim()) ?? [];
  return n === undefined || /%.* of /u.test(words) ? null : Number(n.replace(",", "."));
}

/** A rate a formula takes, as a share, and the cell it stands in; null for one written in the formula. */
interface Rate {
  readonly n: number;
  readonly from: CellModel | null;
}

/** Every rate a formula multiplies or divides by; null where one of these can not be told. */
function ratesOf(model: WorkbookModel, places: Places, root: FormulaNode, t: Tokens, at: CellAt): Rate[] | null {
  const out: Rate[] = [];
  let told = true;
  const rate = (n: FormulaNode): Rate | null => {
    const x = inner(n);
    const v = literalValue(x, t);
    if (v?.kind === "number") return v.n > 0 && v.n < 2 && !Number.isInteger(v.n) ? { n: v.n, from: null } : null;
    const r = places.range(x, t, at);
    const c = r !== null && r.top === r.bottom && r.left === r.right ? places.cell(r) : null;
    if (c === null || formatKind(model.styles.xf(c.xf)?.code ?? "General") !== "percent") return null;
    if (c.input.kind !== "number") told = false;
    return c.input.kind === "number" ? { n: c.input.n, from: c } : null;
  };
  const side = (n: FormulaNode): void => {
    const x = inner(n);
    const one = x.kind === "binary" && (x.op === "+" || x.op === "-") ? literalValue(inner(x.left), t) : null;
    const found = rate(x.kind === "binary" && one?.kind === "number" && one.n === 1 ? x.right : x);
    if (found !== null) out.push(found);
  };
  const walk = (n: FormulaNode): void => {
    if (n.kind === "binary" && (n.op === "*" || n.op === "/")) [n.left, n.right].forEach(side);
    childrenOf(n).forEach(walk);
  };
  walk(root);
  return told ? out : null;
}

const NEAR = 1e-9;
/** Whether a rate is the percent in one of the ways a formula takes it: 0.2, 1.2 and 0.8 for 20%. */
const isFor = (rate: number, percent: number): boolean => [percent / 100, 1 + percent / 100, 1 - percent / 100].some((x) => Math.abs(x - rate) < NEAR);
const YEARLY = /(?<!\p{L})(?:(?:a|per) year|yearly|annual(?:ly)?|p\.? ?a\.?|pro jahr|jährlich|par an)(?!\p{L})/iu;
/** Whether a rate is the part of a month, a quarter or a half of what a label gives for a year: 0.0075 for "9% a year". */
const isPartOfYear = (rate: number, { c, p }: { readonly c: CellModel; readonly p: number }): boolean =>
  c.input.kind === "text" && YEARLY.test(c.input.s) && [2, 4, 12].some((n) => [rate, rate - 1].some((r) => Math.abs((r * 100 * n) / p - 1) < 0.01));
/** The percent a rate is read as: 20 for 0.2 and for 1.2. */
const said = (n: number): string => `${Number((100 * (n > 1 ? n - 1 : n)).toPrecision(10))}%`;

/** `isNew`, `isNewText`: the formulas and the words that the old file did not have. */
export function ratesApart(model: WorkbookModel, isNew: (c: CellModel) => boolean, isNewText: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const places = new Places(model);
  const found = treesIn(model, /[*/]/u, () => true).flatMap(({ cell, cells, root, t }) => {
    const sheet = sheets.get(cell.at.sheet);
    const labels = sheet === undefined ? [] : labelsOf(sheet, cell.at).flatMap((c) => { const p = percentIn(c.input.kind === "text" ? c.input.s : ""); return p === null ? [] : [{ c, p }]; });
    const [label, more] = labels;
    if (sheet === undefined || label === undefined || more !== undefined || !(isNew(cell) || isNewText(label.c))) return [];
    // One of a list whose other rows name no percent and are reckoned alike: "Vinegar 5%" is no rate of tax.
    if (label.c.at.row === cell.at.row && cells.some(({ at: { row } }) => { const other = wordsAt(sheet, row, label.c.at.col); return other?.input.kind === "text" && !other.input.s.includes("%"); })) return [];
    const [rate, second] = ratesOf(model, places, root, t, cell.at) ?? [];
    return rate === undefined || second !== undefined || isFor(rate.n, label.p) || isPartOfYear(rate.n, label) ? [] : [{ cell, cells, sheet, label, rate }];
  });
  return [...Map.groupBy(found, (f) => `${f.sheet.name} ${f.label.c.at.row} ${f.label.c.at.col}`)].flatMap(([key, all]): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { cell, sheet, label, rate } = first;
    const from = rate.from === null ? "" : ` from ${formatA1({ top: rate.from.at.row, bottom: rate.from.at.row, left: rate.from.at.col, right: rate.from.at.col }, rate.from.at.sheet === sheet.key ? null : (sheets.get(rate.from.at.sheet)?.name ?? null))}`;
    return [
      {
        ...{ key: `rate said ${key}`, at: cellsOn(sheet.name, [...new Set(all.flatMap((f) => f.cells.map((c) => c.at)))]), rank: 1 as const },
        seen: `"${cut(label.c.input.kind === "text" ? label.c.input.s : "", 40)}" says ${label.p}%, and \`=${cell.formula?.stored ?? ""}\` takes ${said(rate.n)}${from}`,
        fix: "Put right the one that is wrong",
      },
    ];
  });
}
