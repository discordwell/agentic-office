// Results a save's formulas came to that their writer would want to know of: a value other than the one the line gives
// after its →, also typed after the → of a formula that stands, which gives its own value; and a 0 where all cells of one formula come to 0, with the empty cells a SUMIFS or its like matches on. A
// value after → that the folder laid out says nothing: its line may well have changed the formula under it. A difference
// of 0 is what a check hopes for, and an IF says its own 0, so neither is named.
import { callsOf, functionName, tokenizeFormula } from "../../core/formula/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { areasOf } from "./areas.ts";
import { filled } from "./blocks.ts";
import { mapped, type Moving } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { listsBeside } from "./lists-beside.ts";
import { headedLefts, parseSheet } from "./parse.ts";
import { cellKey, type SheetLayout } from "./sheet.ts";
import { cellText, decimalsOf, formulaPart, numberIn, typed } from "./text.ts";

/** Cells whose value is not the one written, named one by one; past this many the rest are counted. */
const NAMED = 3;
/** Which arguments of a call are criteria, from 0. */
const CRITERIA: Readonly<Record<string, (k: number) => boolean>> = {
  SUMIF: (k) => k === 1,
  COUNTIF: (k) => k === 1,
  AVERAGEIF: (k) => k === 1,
  COUNTIFS: (k) => k % 2 === 1,
  SUMIFS: (k) => k > 0 && k % 2 === 0,
  AVERAGEIFS: (k) => k > 0 && k % 2 === 0,
  MAXIFS: (k) => k > 0 && k % 2 === 0,
  MINIFS: (k) => k > 0 && k % 2 === 0,
};

/** The value after a formula's arrow, "" for none. */
const afterArrow = (text: string): string => text.slice(formulaPart(text).length).replace(/^\s*→\s*/u, "").trim();

/** What a line gives a cell after a →, and the formula before it, "" for a cell that a range line fills. */
interface Given {
  readonly value: string;
  readonly formula: string;
}

/** The value each formula cell of a sheet's file is given after a →, by its address in the file. */
function given(text: string, base: SheetLayout | undefined): Map<string, Given> {
  const out = new Map<string, Given>();
  const put = (row: number, col: number, value: string, formula: string): void => {
    if (value !== "") out.set(cellKey(row, col), { value, formula });
  };
  const own = (t: string): string => (t.startsWith("=") ? formulaPart(t) : "");
  const { parsed } = listsBeside(parseSheet(text), base);
  const lefts = headedLefts(parsed);
  const of = (t: string): string => (t.startsWith("→") ? t.slice(1).trim() : t.startsWith("=") ? afterArrow(t) : "");
  for (const p of parsed) {
    if (p.kind === "cell") put(p.row, p.col, of(p.text), own(p.text));
    if (p.kind === "row") {
      const e = base?.entries.get(`row ${p.row}`);
      const left = e?.kind === "row" ? e.left : (lefts.get(p.row) ?? 1);
      p.cells.forEach((t, k) => put(p.row, left + k, of(t), own(t)));
    }
    if (p.kind === "range") {
      const wide = p.area.right - p.area.left + 1;
      afterArrow(p.text)
        .split(" | ")
        .forEach((v, k) => put(p.area.top + Math.floor(k / wide), p.area.left + (k % wide), v.trim(), own(p.text)));
    }
  }
  return out;
}

const shownIn = (c: CellModel, model: WorkbookModel): string => afterArrow(cellText(c, model));

/** Whether the value written is what the cell shows, or the number it holds at the decimals written. */
function agrees(c: CellModel, model: WorkbookModel, value: string): boolean {
  if (shownIn(c, model).toLowerCase() === value.toLowerCase()) return true;
  const t = typed(value);
  const n = t.kind === "value" ? numberIn(t.value) : null;
  if (c.cached?.kind !== "number") return c.cached?.kind !== "text" || n !== null;
  // Words where the cell holds a number, "→ total", are no value to hold it to.
  if (n === null) return true;
  const unit = 10 ** -(decimalsOf(value) + (value.endsWith("%") ? 2 : 0));
  return Math.abs(c.cached.n - n) <= unit / 2 + 1e-9 * Math.abs(n);
}

/** The call's criteria that are one empty cell each, by the call's name. */
function emptyCriteria(s: SheetModel, c: CellModel, model: WorkbookModel): { readonly fn: string; readonly at: string }[] {
  const t = tokenizeFormula(c.formula?.stored ?? "");
  if (!t.ok) return [];
  const { list, text } = t.tokens;
  return callsOf(list).flatMap((call) => {
    const func = list[call.func];
    const fn = func?.kind === "func" ? functionName(func.name) : "";
    const is = CRITERIA[fn];
    if (is === undefined) return [];
    return call.args.flatMap(([from, to], k) => {
      const own = list.slice(from, to).filter((x) => x.kind !== "space");
      const [one] = own;
      if (!is(k) || own.length !== 1 || one?.kind !== "ref") return [];
      const r = c.formula?.refs.find((x) => x.span[0] >= one.start && x.span[1] <= one.end);
      if (r?.kind !== "cell") return [];
      const on = r.sheet === null ? s : model.sheets.find((x) => x.key === r.sheet);
      const cell = on?.cells.get(r.range.top, r.range.left);
      if (on === undefined || (cell !== undefined && filled(cell))) return [];
      return [{ fn, at: text.slice(one.start, one.end).replaceAll("$", "") }];
    });
  });
}

/** Whether a 0 is the formula's own to give: a difference's, an IF's. */
function zeroSaid(c: CellModel): boolean {
  const t = tokenizeFormula(c.formula?.stored ?? "");
  if (!t.ok) return true;
  const [first] = t.tokens.list;
  if (first?.kind === "func" && /^IF/u.test(functionName(first.name))) return true;
  return t.tokens.list.some((x, k) => k > 0 && x.kind === "op" && t.tokens.text.slice(x.start, x.end) === "-");
}

/** A formula cell the save wrote, as the file now numbers it, and the value its line gives, null for none of its own. */
interface Wrote {
  readonly cell: CellModel;
  readonly value: string | null;
  /** Its line says its result already: a fill's. */
  readonly fill: boolean;
}

/** The cells of the edit's formula, each under the address the folder laid it out at. */
function cellsOf(e: SheetEdit): Area | null {
  if (e.kind === "fill") {
    const p = parseA1(e.range);
    return p.ok ? p.range : null;
  }
  const typedIn = e.kind === "set" && e.under === undefined && typeof e.value === "string" && e.value.startsWith("=");
  const p = typedIn ? parseA1(e.at) : null;
  return p?.ok === true ? p.range : null;
}

function wroteOn(
  s: SheetModel,
  edits: readonly SheetEdit[],
  moves: readonly Moving[],
  value: (at: string) => string | null,
): Wrote[] {
  const out = new Map<string, Wrote>();
  for (const e of edits) {
    const a = cellsOf(e);
    if (a === null) continue;
    for (let row = a.top; row <= a.bottom; row++)
      for (let col = a.left; col <= a.right; col++) {
        const [r, k] = [mapped(row, "rows", moves), mapped(col, "cols", moves)];
        const cell = r === null || k === null ? undefined : s.cells.get(r, k);
        if (cell?.formula != null)
          out.set(cellKey(cell.at.row, cell.at.col), { cell, value: value(cellKey(row, col)), fill: e.kind === "fill" });
      }
  }
  return [...out.values()].toSorted((x, y) => x.cell.at.row - y.cell.at.row || x.cell.at.col - y.cell.at.col);
}

const isZero = (c: CellModel): boolean => c.cached?.kind === "number" && c.cached.n === 0;

/** "Totals!B5 shows 0, not the 493 written after its →; B6 0, not 664; and 2 more". */
function othersLine(s: SheetModel, model: WorkbookModel, wrote: readonly Wrote[]): string[] {
  const off = wrote.filter((w) => w.value !== null && !agrees(w.cell, model, w.value));
  if (off.length === 0) return [];
  const said = off.slice(0, NAMED).map(({ cell, value }, k) => {
    const { row, col } = cell.at;
    const shows = shownIn(cell, model);
    return k === 0
      ? `${formatA1({ top: row, left: col, bottom: row, right: col }, s.name)} shows ${shows}, not the ${value} written after its →`
      : `${cellKey(row, col)} ${shows}, not ${value}`;
  });
  return [`${said.join("; ")}${off.length > NAMED ? `; and ${off.length - NAMED} more` : ""}`];
}

/**
 * "Pay!C3 shows 36, not the 99 typed after its →: …": the values typed after the → of formulas the save left as they
 * are, where the cells show others.
 */
function keptLine(
  s: SheetModel,
  model: WorkbookModel,
  values: readonly (readonly [CellModel, string])[],
): string[] {
  const off = values.filter(([cell, value]) => !agrees(cell, model, value));
  const [first] = off;
  if (first === undefined) return [];
  const [{ at, input }, value] = first;
  const where = formatA1({ top: at.row, left: at.col, bottom: at.row, right: at.col }, s.name);
  const formula = input.kind === "formula" ? input.text : "a formula";
  const others = off.slice(1, NAMED).map(([c, v]) => `; ${cellKey(c.at.row, c.at.col)} ${shownIn(c, model)}, not ${v}`);
  const more = off.length > NAMED ? `; and ${off.length - NAMED} more` : "";
  return [
    `${where} shows ${shownIn(first[0], model)}, not the ${value} typed after its →: a value there is what ${formula} gives, so change the formula or a cell it reads, or type ${value} alone in its place${others.join("")}${more}`,
  ];
}

/** "Totals!B5:B8 come out 0: SUMIFS there matches on empty cells, A5, A6 and A7". */
function zerosLine(s: SheetModel, model: WorkbookModel, wrote: readonly Wrote[]): string[] {
  const forms = Map.groupBy(wrote, (w) => w.cell.formula?.relative ?? "");
  const why = new Map<string, Set<string>>();
  const zeros = [...forms.values()].flatMap((all) => {
    if (!all.every((w) => isZero(w.cell))) return [];
    const empty = all.flatMap((w) => emptyCriteria(s, w.cell, model));
    for (const { fn, at } of empty) why.set(fn, (why.get(fn) ?? new Set()).add(at));
    const told = (w: Wrote): boolean => w.fill || w.value !== null || zeroSaid(w.cell);
    return empty.length > 0 ? all : all.filter((w) => !told(w));
  });
  if (zeros.length === 0) return [];
  const cells = zeros.map((w) => w.cell.at).toSorted((a, b) => a.row - b.row || a.col - b.col);
  const at = areasOf(cells).map((a, k) => formatA1(a, k === 0 ? s.name : null));
  const named = at.slice(0, 2 * NAMED).join(", ") + (at.length > 2 * NAMED ? ` and ${at.length - 2 * NAMED} areas more` : "");
  const because = [...why].map(([fn, ats]) => {
    const list = [...ats];
    const more = list.length > NAMED ? ` and ${list.length - NAMED} more` : "";
    return `${fn} matches on ${list.length === 1 ? "an empty cell" : "empty cells"}, ${list.slice(0, NAMED).join(", ")}${more}`;
  });
  return [`${named} ${cells.length === 1 ? "comes" : "come"} out 0${because.length === 0 ? "" : `: ${because.join("; ")}`}`];
}

/**
 * A line for each sheet's formulas that came to another value than written, one for the values typed after formulas
 * that stand, and one for those that came to 0. `sheets` are the sheets as the folder laid them out.
 */
export function cameOut(
  after: WorkbookModel,
  sheets: readonly string[],
  edits: readonly SheetEdit[],
  named: (sheet: string) => string,
  /** A sheet's file as the agent wrote it and as the folder laid it out. */
  file: (sheet: string) => { readonly text: string; readonly base: SheetLayout | undefined },
): string[] {
  const bySheet = Map.groupBy(
    edits.filter((e) => cellsOf(e) !== null),
    (e) => (e.kind === "tab" ? "" : e.sheet),
  );
  return [...new Set([...sheets, ...bySheet.keys()])].flatMap((name) => {
    const s = after.sheets.find((x) => x.name === named(name));
    const mine = bySheet.get(name) ?? [];
    const { text, base } = file(name);
    if (s === undefined || (text === "" && mine.length === 0)) return [];
    const [now, was] = [given(text, base), given(base?.text ?? "", base)];
    const value = (at: string): string | null => {
      const v = now.get(at)?.value;
      return v === undefined || v === was.get(at)?.value ? null : v;
    };
    const moves = linesMoved(edits, name);
    const wrote = wroteOn(s, mine, moves, value);
    const cells = new Set(wrote.map((w) => w.cell));
    const kept = [...now].flatMap(([key, { formula }]): (readonly [CellModel, string])[] => {
      const [v, p] = [value(key), parseA1(key)];
      if (v === null || !p.ok || formula !== was.get(key)?.formula) return [];
      const [row, col] = [mapped(p.range.top, "rows", moves), mapped(p.range.left, "cols", moves)];
      const cell = row === null || col === null ? undefined : s.cells.get(row, col);
      return cell === undefined || cell.formula === null || cells.has(cell) ? [] : [[cell, v]];
    });
    return [...othersLine(s, after, wrote), ...keptLine(s, after, kept), ...zerosLine(s, after, wrote)];
  });
}
