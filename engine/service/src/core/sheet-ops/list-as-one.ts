// A range in a function or beside an operator that takes one value, inside a function that takes a list, as
// SUM(LEN(A2:A9)), in a formula that is not entered as an array one: Excel takes one cell of it, that of the formula's
// own row or column, or #VALUE! where there is none (taken-as-one.ts). Told only of functions whose arguments are known
// to be taken so, and of no formula with one of the functions that came with Excel's spilling ones.
import { argKind, FUNCTION_CATALOG } from "@agentic-office/contracts";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type FormulaRef } from "../formula/index.ts";
import type { CellModel } from "../sml/index.ts";
import { takenAsOne } from "./taken-as-one.ts";

const words = (s: string): ReadonlySet<string> => new Set(s.split(/\s+/u));
/** Functions of a list alone: nobody hands them the one value of a row. */
const LISTS = words(`SUM SUMPRODUCT AVERAGE COUNT COUNTA MEDIAN SMALL LARGE MATCH TEXTJOIN STDEV STDEV.S STDEV.P STDEVP VAR VAR.S
  VAR.P VARP PERCENTILE PERCENTILE.INC QUARTILE QUARTILE.INC`);
/** Functions that take single values as well, a row's own two among them: MAX(B2-C2,0). */
const EITHER = words("MAX MIN AND OR PRODUCT CONCAT");
/** Functions of one value that Excel hands one cell of a range. */
const ONE = words(`IF IFERROR ABS LEN LEFT RIGHT MID TRIM CLEAN UPPER LOWER PROPER SUBSTITUTE SEARCH FIND EXACT VALUE TEXT CODE ISNUMBER
  ISTEXT ISBLANK ISERROR ISERR ISNA NOT ROUND ROUNDUP ROUNDDOWN INT TRUNC MOD SIGN SQRT EXP LN LOG10 POWER YEAR MONTH DAY WEEKDAY
  HOUR MINUTE DATE DATEVALUE COUNTIF COUNTIFS SUMIF SUMIFS AVERAGEIF AVERAGEIFS MATCH VLOOKUP HLOOKUP`);
/** Those that come to a value of their own where one of theirs is an error, and the lists that count or pass by one. */
const PAST_ERRORS = words("IFERROR IFNA ISNUMBER ISTEXT ISBLANK ISERROR ISERR ISNA COUNTIF COUNTIFS SUMIF SUMIFS AVERAGEIF AVERAGEIFS COUNT COUNTA MATCH");
/** Those of the functions above them that pass an error on. */
const ON = words("ROUND ROUNDUP ROUNDDOWN INT ABS INDEX TEXT SQRT");

export interface ListAsOne {
  /** The range as the formula writes it. */
  readonly range: string;
  /** The cell of it that Excel takes; null for none, where it takes #VALUE!. */
  readonly takes: { readonly row: number; readonly col: number } | null;
  /** Whether the cell then shows #VALUE!, as nothing in the formula passes the error by. */
  readonly fails: boolean;
  /** The formula that takes the range whole as a plain one, SUM written SUMPRODUCT; null where that is not all. */
  readonly whole: string | null;
}

/** The nodes from the formula's top to the token `i`. */
function pathTo(n: FormulaNode | null, i: number): FormulaNode[] {
  if (n === null || i < n.from || i >= n.to) return [];
  const under =
    n.kind === "call" ? n.args
    : n.kind === "binary" ? [n.left, n.right]
    : n.kind === "group" ? [n.inner]
    : n.kind === "prefix" || n.kind === "postfix" ? [n.arg]
    : [];
  return [n, ...under.flatMap((x) => pathTo(x, i))];
}

type Lines = readonly [top: number, bottom: number, left: number, right: number];

/** The lines a reference of several cells spans; null for one cell, and for a name, a table's column or cells of several sheets. */
function linesOf(r: FormulaRef): Lines | null {
  if (r.kind === "whole_cols") return [1, Infinity, r.first, r.last];
  if (r.kind === "whole_rows") return [r.first, r.last, 1, Infinity];
  if (r.kind !== "range") return null;
  const { top, bottom, left, right } = r.range;
  return top === bottom && left === right ? null : [top, bottom, left, right];
}

/** The cell of a range that Excel takes for a formula in `at`; undefined where that is not certain. */
function takenBy([top, bottom, left, right]: Lines, at: CellModel["at"]): ListAsOne["takes"] | undefined {
  const [inRow, inCol] = [at.row >= top && at.row <= bottom, at.col >= left && at.col <= right];
  if (left === right) return inRow ? { row: at.row, col: left } : null;
  if (top === bottom) return inCol ? { row: top, col: at.col } : null;
  return inRow && inCol ? undefined : null;
}

/** The call that takes a list, by the way from it to the range: every step between is an operator, or a function known to take one value there. */
function listOver(path: readonly FormulaNode[]): number {
  for (let k = path.length - 2; k >= 0; k--) {
    const [n, below] = [path[k], path[k + 1]];
    if (n === undefined || below === undefined) return -1;
    if (n.kind === "group" || (n.kind === "binary" && n.op !== ":") || (n.kind === "prefix" && n.op === "-") || (n.kind === "postfix" && n.op === "%")) continue;
    if (n.kind !== "call") return -1;
    const [fn, i] = [functionName(n.name), n.args.indexOf(below)];
    const entry = FUNCTION_CATALOG.functions.get(fn);
    if (entry !== undefined && argKind(entry, i) === "array" && (LISTS.has(fn) || EITHER.has(fn))) return k;
    if (!ONE.has(fn)) return -1;
  }
  return -1;
}

const passesOn = (n: FormulaNode, below: FormulaNode | undefined): boolean => {
  if (n.kind !== "call") return true;
  const fn = functionName(n.name);
  if (fn === "IF") return n.args[0] === below;
  return !PAST_ERRORS.has(fn) && (LISTS.has(fn) || EITHER.has(fn) || ONE.has(fn) || ON.has(fn));
};

export function listAsOne({ at, formula, cm }: CellModel): ListAsOne | null {
  if (formula === null || cm !== null || !/^(?:plain|shared_)/u.test(formula.storage) || !formula.parsed) return null;
  if (!formula.functions.some((f) => LISTS.has(f) || EITHER.has(f))) return null;
  if (formula.functions.some((f) => FUNCTION_CATALOG.functions.get(f)?.arrayCapable !== false)) return null;
  const spans = new Map(formula.refs.flatMap((r) => (r.kind === "external" ? [] : [[r.span[0], linesOf(r)] as const])));
  if (![...spans.values()].some((l) => l !== null)) return null;
  const read = tokenizeFormula(formula.stored);
  if (!read.ok) return null;
  const t = read.tokens;
  const token = takenAsOne(t, (k) => spans.get(k.start) != null, new Set());
  const lines = token === null ? null : (spans.get(token.start) ?? null);
  if (token === null || lines === null) return null;
  const path = pathTo(expressionOf(t), t.list.indexOf(token));
  const k = listOver(path);
  const list = path[k];
  const takes = takenBy(lines, at);
  if (list?.kind !== "call" || takes === undefined) return null;
  const fn = functionName(list.name);
  const alone = list.args.length === 1;
  if (takes !== null && EITHER.has(fn) && !alone) return null;
  const name = t.list[list.from];
  const whole = fn !== "SUM" || !alone || name === undefined ? null : `${t.text.slice(0, name.start)}SUMPRODUCT${t.text.slice(name.end)}`;
  return {
    range: t.text.slice(token.start, token.end),
    takes,
    fails: takes === null && path.every((n, i) => passesOn(n, path[i + 1])),
    whole: whole !== null && plain(whole) ? whole : null,
  };
}

/** Whether a formula takes no range as one value. */
function plain(text: string): boolean {
  const t = tokenizeFormula(text);
  return t.ok && takenAsOne(t.tokens, (k) => k.kind === "ref" && !/^\$?[A-Z]+\$?\d+$/iu.test(t.tokens.text.slice(k.start, k.end)), new Set()) === null;
}
