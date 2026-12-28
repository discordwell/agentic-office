// A formula with what its names stand for written in their place. IronCalc 0.9.1 takes a name for the cells it names and
// for nothing else: one that stands for a number, =A2*Rate, or for a formula, =Total/2 with Total =SUM(Fees[Amount]),
// gives it an error, and one for a cell beside the one that uses it is the same cell everywhere. So the engine is handed
// the name's own formula, as it reads in the cell that uses it; a name of plain cells stays a name. So it is with the same
// cells of several sheets, =SUM(Jan:Dec!B2), which it does not know: a function of many values is handed each sheet's.
import { quoteSheet, type CellAt, type SheetKey } from "@agentic-office/types";
import { functionName, readFormula, relativeTokens, targetText, tokenizeFormula, translateFormula, type SheetNames } from "../formula/index.ts";
import { cellWith } from "../sml/index.ts";
import type { CellModel, DefinedName, FormulaRef, WorkbookModel } from "../sml/index.ts";
import { cellsCalling, formulaCells, withCells } from "./cells.ts";
import { handedSheets, linkedRef, withLinked } from "./linked.ts";
import { toldAs } from "./made-told.ts";
import { nameOf } from "./named.ts";

/** Names inside names, at most; past it a formula stays as it is. */
const DEEPEST = 12;
const BINDERS: ReadonlySet<string> = new Set(["LET", "LAMBDA"]);

/** Whether the engine reads the name as Excel does: it stands for a cell or cells, wherever it is used. */
function isPlace(n: DefinedName): boolean {
  const [ref] = n.refs;
  if (ref === undefined || !isOneRef(n)) return false;
  if (ref.kind === "structured") return ref.table !== null && ref.item !== "this_row";
  if (!("sheet" in ref) || ref.sheet === null) return false;
  return ref.kind === "whole_rows" || ref.kind === "whole_cols" || ((ref.kind === "cell" || ref.kind === "range") && !ref.absolute.includes(false));
}

const isOneRef = ({ refs: [ref, more], formula }: DefinedName): boolean => ref !== undefined && more === undefined && ref.span[0] === 0 && ref.span[1] === formula.length;

/** The names a book has that are written out, or null where every one is a place. */
const kept = new WeakMap<WorkbookModel, ReadonlySet<string> | null>();
function spelledIn(model: WorkbookModel): ReadonlySet<string> | null {
  const had = kept.get(model);
  if (had !== undefined) return had;
  const names = model.names.filter((n) => n.builtin === null && !isPlace(n)).map((n) => n.name.toLowerCase());
  const out = names.length === 0 ? null : new Set(names);
  kept.set(model, out);
  return out;
}

/** The text of a formula in a cell with its names written out; null where it holds none that is, or one cannot be. */
export function spelledText(stored: string, at: CellAt, model: WorkbookModel): string | null {
  const names = spelledIn(model);
  const out = names === null ? null : written(stored, at, model, names, withLinked(model), 0);
  return out === stored ? null : out;
}

/** The formula with its names written out; null where one goes in circles or past what is followed. */
function written(stored: string, at: CellAt, model: WorkbookModel, names: ReadonlySet<string> | null, sheets: SheetNames, deep: number): string | null {
  const t = tokenizeFormula(stored);
  if (!t.ok) return stored;
  let out = "";
  let from = 0;
  for (const k of t.tokens.list) {
    if (k.kind === "ref" && k.prefix !== null && k.target.kind === "error") {
      // A cell of a sheet that is gone: the engine knows the error, and not one of a sheet's.
      out += `${t.tokens.text.slice(from, k.start)}${k.target.raw}`;
      from = k.end;
      continue;
    }
    if (k.kind === "ref" && k.prefix?.first === "") {
      // The cell of the sheet that uses the name.
      out += t.tokens.text.slice(from, k.start) + t.tokens.text.slice(k.start + 1, k.end);
      from = k.end;
      continue;
    }
    if (k.kind === "ref" && k.target.kind === "structured" && k.target.body === "[]") {
      // A name's own formula may be stored so, and the engine reads it with its word.
      out += `${t.tokens.text.slice(from, k.end - 2)}[#Data]`;
      from = k.end;
      continue;
    }
    if (k.kind === "ref" && k.prefix?.book != null) {
      const there = linkedRef(model, k.prefix, k.target);
      const text = there === null ? null : "on" in there ? `${quoteSheet(there.on)}!${targetText(k.target)}` : deep >= DEEPEST ? null : written(there.formula, at, model, names, sheets, deep + 1);
      if (text === null) continue;
      out += `${t.tokens.text.slice(from, k.start)}${text}`;
      from = k.end;
      continue;
    }
    if (k.kind !== "ref" || k.target.kind !== "name" || names?.has(k.target.name.toLowerCase()) !== true) continue;
    const sheet = k.prefix?.first == null ? at.sheet : (sheets.key(k.prefix.first) ?? at.sheet);
    const name = nameOf(model, k.target.name, sheet);
    if (name === undefined || isPlace(name)) continue;
    const here = translateFormula(name.formula, { row: 1, col: 1 }, at);
    const text = here === null || deep >= DEEPEST ? null : written(here.text, at, model, names, sheets, deep + 1);
    if (text === null) return null;
    // A function that takes cells, as ROWS does, takes them with no brackets round them.
    out += `${t.tokens.text.slice(from, k.start)}${isOneRef(name) ? text : `(${text})`}`;
    from = k.end;
  }
  return from === 0 ? stored : out + t.tokens.text.slice(from);
}

/** Functions that take each sheet's cells one after the other as Excel takes those of several sheets at once. */
const OF_MANY: ReadonlySet<string> = new Set("SUM AVERAGE AVERAGEA COUNT COUNTA MAX MAXA MIN MINA PRODUCT STDEV STDEVA STDEVP STDEVPA STDEV.S STDEV.P VAR VARA VARP VARPA VAR.S VAR.P".split(" "));

/** The formula with the cells of several sheets named sheet by sheet, where a function of many values takes them. */
function sheetBySheet(stored: string, model: WorkbookModel, sheets: SheetNames): string {
  const t = tokenizeFormula(stored);
  if (!t.ok) return stored;
  const { list, text } = t.tokens;
  const near = (k: number, step: 1 | -1): string | undefined => {
    let i = k + step;
    while (list[i]?.kind === "space") i += step;
    return list[i]?.kind;
  };
  // The function each open bracket belongs to, the innermost last.
  const within: string[] = [];
  let out = "";
  let from = 0;
  for (const [i, k] of list.entries()) {
    const before = list[i - 1];
    if (k.kind === "open") within.push(before?.kind === "func" ? functionName(before.name) : "");
    if (k.kind === "close") within.pop();
    if (k.kind !== "ref" || k.prefix?.first == null || k.prefix.last === null || k.prefix.book !== null) continue;
    const [a, z] = [sheets.key(k.prefix.first), sheets.key(k.prefix.last)].map((key) => model.sheets.findIndex((s) => s.key === key));
    const alone = ["open", "comma"].includes(near(i, -1) ?? "") && ["close", "comma"].includes(near(i, 1) ?? "");
    if (a === undefined || z === undefined || a < 0 || z < 0 || !alone || !OF_MANY.has(within.at(-1) ?? "")) continue;
    const cells = text.slice(text.lastIndexOf("!", k.end) + 1, k.end);
    const each = model.sheets.slice(Math.min(a, z), Math.max(a, z) + 1).filter((s) => s.kind === "worksheet").map((s) => `${quoteSheet(s.name)}!${cells}`);
    out += text.slice(from, k.start) + each.join(",");
    from = k.end;
  }
  return from === 0 ? stored : out + text.slice(from);
}

/** Whether a formula holds what the engine is handed another way. */
const isHanded = (f: NonNullable<CellModel["formula"]>, names: ReadonlySet<string> | null): boolean =>
  f.stored.includes("!#REF!") || f.refs.some((r) => r.kind === "three_d" || r.kind === "external" || (r.kind === "name" && names?.has(r.name.toLowerCase()) === true));

/** Functions that the engine works out as Excel does in a plain formula too. */
const OF_THEMSELVES = /\b(?:UNIQUE|SORT|SORTBY|FILTER|SEQUENCE|RANDARRAY|TRANSPOSE|VSTACK|HSTACK|TAKE|DROP|EXPAND|CHOOSECOLS|CHOOSEROWS|TOCOL|TOROW|WRAPCOLS|WRAPROWS|XLOOKUP|INDEX|OFFSET|INDIRECT|LET|LAMBDA)\(/iu;

/** Whether a formula uses a name that stands for a formula over several cells or values, which Excel always works out as an array one. */
function usesArray(refs: readonly FormulaRef[], on: SheetKey, model: WorkbookModel, deep = 0): boolean {
  return refs.some((r) => {
    const name = r.kind === "name" && deep < DEEPEST ? nameOf(model, r.name, r.sheet ?? on) : undefined;
    if (name === undefined) return false;
    if (isOneRef(name)) return usesArray(name.refs, on, model, deep + 1);
    if (OF_THEMSELVES.test(name.formula)) return false;
    return name.formula.includes("{") || name.refs.some((x) => x.kind !== "cell" && x.kind !== "external" && (x.kind !== "range" || x.range.top !== x.range.bottom || x.range.left !== x.range.right)) || usesArray(name.refs, on, model, deep + 1);
  });
}

const cells = new WeakMap<CellModel, { readonly model: WorkbookModel; readonly cell: CellModel }>();

/** The cell with its formula's names written out; the cell itself where there is nothing to write. */
export function spelled(c: CellModel, model: WorkbookModel): CellModel {
  const f = c.formula;
  const names = spelledIn(model);
  if (f === null || !isHanded(f, names)) return c;
  const had = cells.get(c);
  if (had?.model === model) return had.cell;
  const sheets = withLinked(model);
  // A name of LET or LAMBDA may be one of the workbook's too.
  const named = f.functions.some((x) => BINDERS.has(x)) || (names === null && model.links.length === 0 && !f.stored.includes("!#REF!")) ? f.stored : written(f.stored, c.at, model, names, sheets, 0);
  const stored = named === null ? null : sheetBySheet(named, model, sheets);
  const t = stored === null || stored === f.stored ? null : tokenizeFormula(stored);
  const { beyond: _, ...own } = f;
  const array = f.storage === "plain" && f.spill === null && usesArray(f.refs, c.at.sheet, model) ? { storage: "array" as const, spill: { sheet: c.at.sheet, top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col } } : {};
  const cell = stored === null || t?.ok !== true ? c : cellWith(c, { formula: { ...own, ...readFormula(stored, sheets), ...array, stored, relative: relativeTokens(t.tokens, c.at) } });
  cells.set(c, { model, cell });
  return cell;
}

const BY_THE_DAY: ReadonlySet<string> = new Set(["TODAY", "NOW"]);
const SAYS_THE_DAY = /\b(?:TODAY|NOW)\s*\(/iu;

/** The formula cells that count by the day: they call TODAY or NOW, themselves or in a name's formula. */
export const cellsByTheDay = (model: WorkbookModel): readonly CellModel[] =>
  model.names.some((n) => SAYS_THE_DAY.test(n.formula))
    ? formulaCells(model).filter((c) => spelled(c, model).formula?.functions.some((f) => BY_THE_DAY.has(f)) === true)
    : cellsCalling(model, "by the day", BY_THE_DAY);

const books = new WeakMap<WorkbookModel, WorkbookModel>();

/** The workbook with every formula's names written out. */
export function spelledBook(model: WorkbookModel): WorkbookModel {
  if (spelledIn(model) === null && !formulaCells(model).some((c) => c.formula !== null && isHanded(c.formula, null))) return model;
  const had = books.get(model);
  if (had !== undefined) return had;
  const changed = new Map(formulaCells(model).flatMap((c) => {
    const now = spelled(c, model);
    return now === c ? [] : [[c, now] as const];
  }));
  const { sheets } = handedSheets(model);
  const read = new Set([...changed.values()].flatMap((c) => c.formula?.refs.flatMap((r) => ("sheet" in r && r.sheet !== null ? [r.sheet] : [])) ?? []));
  const linked = sheets.filter((s) => read.has(s.key));
  const own = withCells(model, changed);
  const out = toldAs(linked.length === 0 ? own : { ...own, sheets: [...own.sheets, ...linked] }, model);
  books.set(model, out);
  return out;
}
