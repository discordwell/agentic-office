// What the formulas of a workbook look for as it is written, and the line of cells they look along: the criterion of a
// SUMIF or a COUNTIFS, the first argument of a MATCH, a VLOOKUP or an XLOOKUP that takes no near value, and the word an
// IF compares a cell with, along that cell's column. The word is typed into the formula or stands in a cell of its own. A pattern (oak*), a comparison (">5") and what a formula puts
// together itself are none of these, nor is a line that holds the cell itself.
import type { CellValue } from "@agentic-office/contracts";
import type { CellAt, RangeAt } from "@agentic-office/types";
import { allCells, childrenOf, inner, literalValue, Places, type CallNode } from "../../core/calc/index.ts";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";

export interface Asks {
  /** What a formula looks for, and the cell that holds it, null for one typed into the formula. */
  readonly value: Extract<CellValue, { readonly kind: "text" | "number" }>;
  readonly key: CellModel | null;
  /** The line of cells, to the sheet's last filled one. */
  readonly line: RangeAt;
  /** A lookup, to which the number 1042 and the text "1042" are two values; a criterion takes both. */
  readonly strict: boolean;
}
export interface Sought extends Asks {
  /** The formula's cell. */
  readonly cell: CellModel;
}

const READS = /(?:MATCH|LOOKUP|(?:COUNT|SUM|AVERAGE|MAX|MIN)IFS?)\(|(?:=|<>)\s*"|"\s*(?:=|<>)/iu;
/** Formulas read; a workbook of more is read so far. */
const FORMULAS = 20_000;
const PATTERN = /[*?~]|^(?:[<>=]|$)/u;

interface Asked {
  readonly key: FormulaNode;
  readonly line: FormulaNode;
  /** The column or the row of a table it looks along; the column a cell stands in. */
  readonly edge?: "left" | "top" | "column";
  readonly strict: boolean;
}

/** Whether an argument asks for the value itself: 0 or FALSE, or one left out where that is what it means. */
function exact(n: FormulaNode | null | undefined, t: Tokens, left: boolean): boolean {
  if (n === undefined) return left;
  const v = n === null ? null : literalValue(n, t);
  return n === null || (v?.kind === "number" && v.n === 0) || (v?.kind === "bool" && !v.b);
}

/** Pairs of a line and its criterion, from the `from`th argument on. */
const pairs = (args: CallNode["args"], from: number): Asked[] =>
  args.flatMap((line, k) => {
    const key = args[k + 1];
    return k < from || (k - from) % 2 !== 0 || line === null || key == null ? [] : [{ key, line, strict: false }];
  });

/** What a call looks for, and where. */
function askedBy({ name, args }: CallNode, t: Tokens): Asked[] {
  const fn = functionName(name);
  if (/^(?:COUNT|SUM|AVERAGE)IF$/u.test(fn)) return pairs(args.slice(0, 2), 0);
  if (fn === "COUNTIFS") return pairs(args, 0);
  if (/^(?:SUM|AVERAGE|MAX|MIN)IFS$/u.test(fn)) return pairs(args, 1);
  const [key, line, third, fourth, fifth] = args;
  if (key == null || line == null) return [];
  const asked = { key, line, strict: true };
  if (fn === "MATCH") return exact(third, t, false) ? [asked] : [];
  if (fn === "XMATCH") return exact(third, t, true) ? [asked] : [];
  if (fn === "XLOOKUP") return exact(fifth, t, true) ? [asked] : [];
  if (fn !== "VLOOKUP" && fn !== "HLOOKUP") return [];
  return exact(fourth, t, false) ? [{ ...asked, edge: fn === "VLOOKUP" ? "left" : "top" }] : [];
}

/** The word a formula compares a cell or a line of cells with: B2="Timber". */
function comparedBy(n: FormulaNode, t: Tokens): Asked[] {
  if (n.kind !== "binary" || (n.op !== "=" && n.op !== "<>")) return [];
  const word = (x: FormulaNode): boolean => literalValue(x, t)?.kind === "text";
  const asked = (key: FormulaNode, line: FormulaNode): Asked[] =>
    word(key) && !word(line) ? [{ key, line, edge: "column", strict: false }] : [];
  return [...asked(n.right, n.left), ...asked(n.left, n.right)];
}

/** The line of cells an argument names, cut at the sheet's last filled cell; null for a block and for one not in cells. */
function lineOf({ line, edge }: Asked, t: Tokens, at: CellAt, places: Places): RangeAt | null {
  const all = places.range(line, t, at);
  if (all === null) return null;
  const one = all.top === all.bottom && all.left === all.right;
  const r =
    edge === "left"
      ? { ...all, right: all.left }
      : edge === "top"
        ? { ...all, bottom: all.top }
        : edge === "column" && one
          ? { ...all, top: 1, bottom: Number.MAX_SAFE_INTEGER }
          : all;
  if (r.top !== r.bottom && r.left !== r.right) return null;
  const cut = places.cut({ kind: "cells", range: r }, r.left === r.right ? "down" : "across");
  return cut.kind === "cells" ? cut.range : null;
}

export const holds = (r: RangeAt, c: CellAt): boolean =>
  r.sheet === c.sheet && c.row >= r.top && c.row <= r.bottom && c.col >= r.left && c.col <= r.right;

/** What a formula at `at` looks for. */
export function asksOf(formula: string, at: CellAt, places: Places): Asks[] {
  const tokens = tokenizeFormula(formula);
  const root = tokens.ok ? expressionOf(tokens.tokens) : null;
  if (!tokens.ok || root === null) return [];
  const t = tokens.tokens;
  const out: Asks[] = [];
  const walk = (n: FormulaNode): void => {
    for (const asked of n.kind === "call" ? askedBy(n, t) : comparedBy(n, t)) {
      const typed = literalValue(asked.key, t);
      const from = typed === null ? places.range(inner(asked.key), t, at) : null;
      const one = from !== null && from.top === from.bottom && from.left === from.right;
      const key = one ? places.cell(from) : null;
      const value = typed ?? (key === null ? null : valueOf(key));
      const line = lineOf(asked, t, at, places);
      if (value === null || line === null || (key !== null && holds(line, key.at))) continue;
      if (value.kind === "number" || (value.kind === "text" && !PATTERN.test(value.s)))
        out.push({ value, key, line, strict: asked.strict });
    }
    childrenOf(n).forEach(walk);
  };
  walk(root);
  return out;
}

/** What each formula of the workbook looks for. */
export function soughtIn(model: WorkbookModel): Sought[] {
  const places = new Places(model);
  const out: Sought[] = [];
  let read = 0;
  for (const cell of allCells(model)) {
    const stored = cell.formula?.stored ?? "";
    if (!READS.test(stored)) continue;
    if (++read > FORMULAS) break;
    for (const asks of asksOf(stored, cell.at, places)) out.push({ cell, ...asks });
  }
  return out;
}
