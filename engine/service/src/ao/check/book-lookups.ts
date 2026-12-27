// Lookups that give a wrong row or a wrong column since the list they look in was changed, with no error to tell of it:
// one for the nearest value, `VLOOKUP(B2, Rates!A:B, 2)`, in a list that is in rising order no more, as a script leaves
// it that adds a step at its end; and one that asks for the third column by a typed 3, in a table a column went into.
import type { CellValue } from "@agentic-office/contracts";
import { columnLetters, formatA1, quoteSheet, type CellAt, type RangeAt } from "@agentic-office/types";
import { allCells, childrenOf, inner, literalValue, Places, type CallNode } from "../../core/calc/index.ts";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { colsNow, rowsNow } from "./book-rows.ts";
import { sheetsNow } from "./book-things.ts";
import { cut, type Finding } from "./things.ts";

const LOOKS = /(?:MATCH|LOOKUP|INDEX)\(/iu;
/** Formulas read; a workbook of more is read so far. */
const FORMULAS = 20_000;
/** Cells of a list held against each other. */
const LONG = 100_000;

export interface Call {
  readonly cell: CellModel;
  readonly cells: readonly CellModel[];
  readonly name: string;
  readonly args: CallNode["args"];
  readonly t: Tokens;
}
interface Tree {
  readonly cell: CellModel;
  /** With the others of its form, where those are taken together. */
  readonly cells: readonly CellModel[];
  readonly root: FormulaNode;
  readonly t: Tokens;
}

// Kept by the workbook, which never changes once read: a check looks through its formulas some twenty times.
const formulasKnown = new WeakMap<WorkbookModel, readonly CellModel[]>();
function formulasOf(model: WorkbookModel): readonly CellModel[] {
  const all = formulasKnown.get(model) ?? [...allCells(model)].filter((c) => c.formula !== null);
  formulasKnown.set(model, all);
  return all;
}
type Parsed = Pick<Tree, "root" | "t"> | null;
const parsedKnown = new WeakMap<CellModel, Parsed>();
function parsed(cell: CellModel): Parsed {
  const had = parsedKnown.get(cell);
  if (had !== undefined) return had;
  const tokens = tokenizeFormula(cell.formula?.stored ?? "");
  const root = tokens.ok ? expressionOf(tokens.tokens) : null;
  const is = tokens.ok && root !== null ? { root, t: tokens.tokens } : null;
  parsedKnown.set(cell, is);
  return is;
}

/** The formulas whose text `looks` finds, each as its parts; with `of`, those of the cells it takes, and a column's formulas of one form as their first. */
export function treesIn(model: WorkbookModel, looks: RegExp, of: ((c: CellModel) => boolean) | null = null): Tree[] {
  const out: Tree[] = [];
  const forms = new Map<string, CellModel[]>();
  for (const cell of formulasOf(model)) {
    const stored = cell.formula?.stored ?? "";
    if (!looks.test(stored) || of?.(cell) === false) continue;
    const key = of !== null ? `${cell.at.sheet} ${cell.at.col} ${cell.formula?.relative ?? ""}` : "";
    const same = of !== null ? forms.get(key) : undefined;
    if (same !== undefined) {
      same.push(cell);
      continue;
    }
    if (out.length > FORMULAS) break;
    const cells = [cell];
    forms.set(key, cells);
    const parts = parsed(cell);
    if (parts !== null) out.push({ cell, cells, ...parts });
  }
  return out;
}

/** The calls in the formulas whose text `looks` finds. */
export function callsIn(model: WorkbookModel, looks: RegExp = LOOKS, of: ((c: CellModel) => boolean) | null = null): Call[] {
  return treesIn(model, looks, of).flatMap(({ cell, cells, root, t }) => {
    const out: Call[] = [];
    const walk = (n: FormulaNode): void => {
      if (n.kind === "call") out.push({ cell, cells, name: functionName(n.name), args: n.args, t });
      childrenOf(n).forEach(walk);
    };
    walk(root);
    return out;
  });
}

const numberIn = (n: FormulaNode | null | undefined, t: Tokens): number | null => {
  const v = n == null ? null : literalValue(n, t);
  return v?.kind === "number" ? v.n : v?.kind === "bool" ? Number(v.b) : null;
};

/** The line of cells in which a call looks for the nearest value, and whether it has to rise or to fall; null for one that asks for the value itself. */
function nearIn({ name, args, t, cell }: Call, places: Places): { readonly line: RangeAt; readonly way: 1 | -1 } | null {
  const [key, table, third, fourth] = args;
  // Whoever looks for a typed 9.99E+307 or "zzz" wants the last value of a list in any order.
  if (key == null || table == null || literalValue(key, t) !== null || key.kind === "call") return null;
  const way = name === "MATCH" ? (third === undefined ? 1 : numberIn(third, t)) : name === "VLOOKUP" || name === "HLOOKUP" ? (fourth === undefined ? 1 : numberIn(fourth, t)) : name === "LOOKUP" ? 1 : null;
  const all = way === null || way === 0 ? null : places.range(inner(table), t, cell.at);
  if (all === null || way === null) return null;
  const isDown = name === "VLOOKUP" || (name !== "HLOOKUP" && (name === "MATCH" ? all.left === all.right : all.bottom - all.top >= all.right - all.left));
  const line = isDown ? { ...all, right: all.left } : { ...all, bottom: all.top };
  if (line.top !== line.bottom && line.left !== line.right) return null;
  const short = places.cut({ kind: "cells", range: line }, isDown ? "down" : "across");
  return short.kind === "cells" ? { line: short.range, way: way < 0 ? -1 : 1 } : null;
}

interface Step {
  readonly cell: CellModel;
  readonly value: Extract<CellValue, { readonly kind: "text" | "number" }>;
}
/** The first two values of a line that stand against its order, of the kind that most of it holds; null for one in order. */
function against(sheet: SheetModel | undefined, { top, bottom, left, right }: RangeAt, way: 1 | -1): readonly [Step, Step] | null {
  if (sheet === undefined || (bottom - top + 1) * (right - left + 1) > LONG) return null;
  const all: Step[] = [];
  for (let row = top; row <= bottom; row++)
    for (let col = left; col <= right; col++) {
      const cell = sheet.cells.get(row, col);
      const value = cell === undefined ? null : valueOf(cell);
      if (cell !== undefined && (value?.kind === "number" || (value?.kind === "text" && value.s.trim() !== ""))) all.push({ cell, value });
    }
  const numbers = all.filter((s) => s.value.kind === "number");
  // Words are put in order by rules of their own; two that go one way by letters and the other way by those are left.
  const isWrong = (a: Step["value"], b: Step["value"]): boolean =>
    a.kind === "number" && b.kind === "number"
      ? (b.n - a.n) * way < 0
      : a.kind === "text" && b.kind === "text" && a.s.toLowerCase() !== b.s.toLowerCase() && (a.s.toLowerCase() > b.s.toLowerCase()) === way > 0 && a.s.localeCompare(b.s, "en", { sensitivity: "base" }) * way > 0;
  const line = numbers.length * 2 > all.length || numbers.length > 1 ? numbers : all.filter((s) => s.value.kind === "text");
  if (line.length < 2) return null;
  const k = line.findIndex((s, i) => i > 0 && isWrong((line[i - 1] as Step).value, s.value));
  return k < 0 ? null : [line[k - 1] as Step, line[k] as Step];
}

const nameOf = (model: WorkbookModel, r: RangeAt): string => `${quoteSheet(model.sheets.find((s) => s.key === r.sheet)?.name ?? "")}!${formatA1(r, null)}`;
const saidOf = ({ value }: Step): string => (value.kind === "number" ? String(value.n) : `"${cut(value.s, 24)}"`);
const a1 = ({ at }: CellModel): string => `${columnLetters(at.col)}${at.row}`;

interface Said {
  readonly key: string;
  readonly cell: CellModel;
  readonly seen: string;
  readonly fix: string;
}

function nearBehind(was: WorkbookModel, now: WorkbookModel): Said[] {
  const [had, has] = [new Places(was), new Places(now)];
  const sheets = new Map([...sheetsNow(was, now)].map(([a, b]) => [b.key, a] as const));
  const wrongBefore = new Set(callsIn(was).flatMap((c) => {
    const near = nearIn(c, had);
    return near !== null && against(was.sheets.find((s) => s.key === near.line.sheet), near.line, near.way) !== null ? [`${near.line.sheet} ${near.line.left} ${near.way}`] : [];
  }));
  return callsIn(now).flatMap((c): Said[] => {
    const near = nearIn(c, has);
    const list = near === null ? undefined : now.sheets.find((s) => s.key === near.line.sheet);
    const steps = near === null ? null : against(list, near.line, near.way);
    const old = list === undefined ? undefined : sheets.get(list.key);
    if (near === null || steps === null || (old !== undefined && wrongBefore.has(`${old.key} ${near.line.left} ${near.way}`))) return [];
    const [first, second] = steps;
    const order = near.way > 0 ? "rising" : "falling";
    return [
      {
        key: `near ${nameOf(now, near.line)}`,
        cell: c.cell,
        seen: `for the nearest value in ${nameOf(now, near.line)}, and Excel finds that only in a list in ${order} order: ${a1(second.cell)} holds ${saidOf(second)} after ${saidOf(first)} in ${a1(first.cell)}`,
        fix: `Put that list in ${order} order, each row as a whole, or have the ${c.name} ask for the value itself (${c.name === "MATCH" ? "0" : "FALSE"} as its last argument) where that is meant`,
      },
    ];
  });
}

interface Picks {
  readonly table: RangeAt;
  readonly at: number;
  readonly number: number;
  readonly across: boolean;
}
/** The column of a table that a call asks for by a typed number. */
function picksIn({ name, args, t, cell }: Call, places: Places): Picks | null {
  const [first, second, third] = args;
  const [source, by] = name === "VLOOKUP" ? [second, third] : name === "INDEX" ? [first, third] : [null, null];
  const number = numberIn(by, t);
  const table = source == null || number === null ? null : places.range(inner(source), t, cell.at);
  return table === null || number === null || number < 2 || table.left === table.right ? null : { table, number, at: table.left + number - 1, across: true };
}

const wordsIn = (s: SheetModel, row: number, col: number): string => {
  const c = s.cells.get(row, col);
  return c?.input.kind === "text" && c.formula === null ? c.input.s.trim() : "";
};
/** The heading of a table's column: in the row over it where that has words over most of them, or in its first. */
function headOf(s: SheetModel, col: number, { top, left, right }: RangeAt): string {
  const cols = Array.from({ length: right - left + 1 }, (_, k) => left + k);
  const isOver = top > 1 && cols.filter((c) => wordsIn(s, top - 1, c) !== "").length * 2 > cols.length;
  return wordsIn(s, isOver ? top - 1 : top, col);
}

function columnsBehind(was: WorkbookModel, now: WorkbookModel): Said[] {
  const pairs = [...sheetsNow(was, now)];
  const moved = new Map(pairs.flatMap(([a, b]) => {
    const cols = colsNow(a, b, rowsNow(a, b));
    return cols.moved ? [[b.key, { old: a, sheet: b, now: cols.now }] as const] : [];
  }));
  if (moved.size === 0) return [];
  const [had, has] = [new Places(was), new Places(now)];
  const before = Map.groupBy(callsIn(was).flatMap((c) => picksIn(c, had) ?? []), (p) => `${p.table.sheet} ${p.number}`);
  return callsIn(now).flatMap((c): Said[] => {
    const p = picksIn(c, has);
    const list = p === null ? undefined : moved.get(p.table.sheet);
    if (p === null || list === undefined) return [];
    // The table it asked by the same number before, from the column that is its first one now.
    const old = (before.get(`${list.old.key} ${p.number}`) ?? []).find((o) => list.now.get(o.table.left) === p.table.left);
    const to = old === undefined ? undefined : list.now.get(old.at);
    if (old === undefined || to === undefined || to === p.at) return [];
    const [asked, gets] = [headOf(list.old, old.at, old.table), headOf(list.sheet, p.at, p.table)];
    if (asked === "" || gets === "" || asked === gets || headOf(list.sheet, to, p.table) !== asked) return [];
    const wide = to > p.table.right ? `Have the table reach column ${columnLetters(to)} and ask` : "Ask";
    return [
      {
        key: `column number ${nameOf(now, p.table)} ${p.number}`,
        cell: c.cell,
        seen: `for column ${p.number} of ${nameOf(now, p.table)}, which was "${cut(asked, 32)}" and is "${cut(gets, 32)}" now: the columns moved, and the typed number stayed`,
        fix: `${wide} for column ${to - p.table.left + 1}, "${cut(asked, 32)}"`,
      },
    ];
  });
}

/** Lookups that give another row or column than they did, a line for each list. `placesOf` says cells as a person does. */
export function lookupsBehind(was: WorkbookModel, now: WorkbookModel, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const all = [...nearBehind(was, now), ...columnsBehind(was, now)];
  return [...Map.groupBy(all, (s) => `${s.cell.at.sheet} ${s.key}`)].flatMap(([key, found]): Finding[] => {
    const [first] = found;
    if (first === undefined) return [];
    const cells = [...new Set(found.map((s) => s.cell.at))];
    return [{ key: `lookup ${key}`, at: cellsOn(now.sheets.find((s) => s.key === first.cell.at.sheet)?.name ?? "", cells), seen: `${cells.length === 1 ? "it looks" : "they look"} ${first.seen}`, fix: first.fix, rank: 1 }];
  });
}
