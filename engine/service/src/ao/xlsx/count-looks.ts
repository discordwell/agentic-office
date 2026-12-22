// A count shows whole. A new cell takes the number format of the rows above it, of its row or of its column, so a count
// written under loads shown 0.0 would read 13.0, and under money £13.00. A new cell whose formula gives a count, or a
// whole number typed where its row's or column's label says it counts, takes no decimals instead, and keeps the rest of
// the look. One in a column of counts keeps that column's format, and one that a look line of the save names keeps that.
import { givesCount } from "../../core/formula/index.ts";
import { isFilled, textOf } from "../../core/regions/grid.ts";
import { columnAt } from "../../core/sheet-ops/context.ts";
import { columnXf, startXf } from "../../core/sheet-ops/index.ts";
import { formatKind, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { columnNumber, formatA1, parseA1, type ValueInput, type XfIndex } from "@agentic-office/types";
import { anchored, mapped } from "./changed.ts";
import type { From, SheetEdit, Under } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { namesNumber } from "./row-below.ts";

type Look = Extract<SheetEdit, { kind: "look" }>;
/** A cell the save writes where none was, in the folder's numbers; `under`: of a line the save inserts. */
interface New {
  readonly row: number;
  readonly col: number;
  readonly value: ValueInput;
  readonly from: From;
  readonly under?: Pick<Under, "axis" | "after">;
  /** The rows of a range line it is the first of. */
  readonly rows: number;
}

const COUNTS = /\b(?:count|headcount|number|how many)\b|\bno\. of\b|^#/iu;
/** Words that make a figure of a count another than whole. */
const NOT_WHOLE = /\b(?:average|mean|median|rate|share|per)\b|%/iu;
const saysCount = (label: string | null): boolean => label !== null && COUNTS.test(label) && !NOT_WHOLE.test(label);

/** Rows looked up a column for the figure whose format a new one takes. */
const NEAR = 64;

/** The format a count takes in the place of `code`; null where that shows it whole. */
function wholeCode(code: string): string | null {
  const kind = formatKind(code);
  if (kind === "general" || kind === "text" || kind === "other") return null;
  if (kind === "number" && !/\.[0#?]/u.test(code)) return null;
  return code.includes("#,##") ? "#,##0" : "0";
}

/** The new cells of a sheet's edits. */
function newCells(edits: readonly SheetEdit[], sheet: SheetModel): New[] {
  const empty = (row: number, col: number): boolean => !isFilled(sheet.cells.get(row, col));
  return edits.flatMap((e): New[] => {
    if (e.kind === "insert")
      return (e.axis === "rows" ? (e.values ?? []) : []).flatMap((row, k) =>
        Object.entries(row).map(([letters, value]) => ({
          row: e.after + 1 + k,
          col: columnNumber(letters),
          value,
          from: e.from,
          under: { axis: "rows", after: e.after },
          rows: 1,
        })),
      );
    if (e.kind !== "set" && e.kind !== "fill") return [];
    const a = parseA1(e.kind === "set" ? e.at : e.range);
    if (!a.ok) return [];
    const { top: row, left: col, bottom } = a.range;
    const under = e.kind === "set" ? e.under : undefined;
    if (under?.row !== undefined || (under === undefined && !empty(row, col))) return [];
    const value = e.kind === "set" ? e.value : e.formula;
    return [{ row, col, value, from: e.from, rows: bottom - row + 1, ...(under === undefined ? {} : { under }) }];
  });
}

const isFormula = (v: ValueInput): v is string => typeof v === "string" && v.startsWith("=");
const wordsOf = (v: ValueInput): string | null =>
  typeof v === "string" && !isFormula(v) ? v : v !== null && typeof v === "object" && "text" in v ? v.text : null;

/** What stands on a sheet as the save leaves it, as far as labels go: its new cells over what the folder shows. */
class Sheet {
  readonly #sheet: SheetModel;
  readonly #new = new Map<string, New>();
  readonly #rows = new Map<string, { col: number; words: string }[]>();
  readonly #heads = new Map<string, string | null>();

  constructor(sheet: SheetModel, cells: readonly New[]) {
    this.#sheet = sheet;
    for (const c of cells) {
      this.#new.set(this.#key(c, c.row, c.col), c);
      const words = wordsOf(c.value);
      if (words !== null) this.#row(c).push({ col: c.col, words });
    }
  }

  /** New rows are numbered as the rows they push down are, so each insert's lines have keys of their own. */
  #key({ under }: New, row: number, col: number): string {
    return `${under?.axis === "rows" ? under.after : ""}:${row}:${col}`;
  }

  #row(c: New): { col: number; words: string }[] {
    const key = this.#key(c, c.row, 0);
    const known = this.#rows.get(key);
    if (known !== undefined) return known;
    const held = c.under?.axis === "rows" ? [] : this.#sheet.cells.row(c.row);
    const texts = held.flatMap((x) => {
      const words = textOf(x);
      return words === null ? [] : [{ col: x.at.col, words }];
    });
    this.#rows.set(key, texts);
    return texts;
  }

  /** The words nearest at its left in its row. */
  #left(c: New): string | null {
    let near: { col: number; words: string } | null = null;
    for (const t of this.#row(c)) if (t.col < c.col && t.col > (near?.col ?? 0)) near = t;
    return near?.words ?? null;
  }

  /** The words over the run of new numbers it is in. */
  #over(c: New): string | null {
    const above = this.#key(c, c.row - 1, c.col);
    const next = this.#new.get(above);
    const held = c.under?.axis === "rows" ? null : textOf(this.#sheet.cells.get(c.row - 1, c.col));
    const words = next === undefined ? held : (wordsOf(next.value) ?? this.#heads.get(above) ?? null);
    this.#heads.set(this.#key(c, c.row, c.col), words);
    return words;
  }

  counts(c: New): boolean {
    if (isFormula(c.value)) return givesCount(c.value.slice(1));
    const over = this.#over(c);
    return Number.isInteger(c.value) && (saysCount(this.#left(c)) || saysCount(over));
  }
}

/** The format of the nearest number of its row, which a new column beside a table takes. */
function besideCode(model: WorkbookModel, sheet: SheetModel, c: New): string {
  const left = sheet.cells.row(c.row).findLast((x) => x.at.col < c.col && isFilled(x) && textOf(x) === null);
  return left === undefined ? "General" : (model.styles.xf(left.xf)?.code ?? "General");
}

/** The number format a new cell would take, but for what it counts; `look`: what its line takes from the row above. */
function codeTaken(model: WorkbookModel, sheet: SheetModel, c: New, look: Look | undefined): string {
  const code = (xf: XfIndex): string => model.styles.xf(xf)?.code ?? "General";
  if (look?.target.numberFormat !== undefined) return look.target.numberFormat;
  const at = (row: number, col: number) => ({ sheet: sheet.key, row, col });
  const like = look?.target.like === undefined ? null : parseA1(look.target.like);
  if (like?.ok === true) return code(startXf(sheet, at(like.range.top, like.range.left)));
  if (c.under !== undefined)
    return code(startXf(sheet, c.under.axis === "rows" ? at(c.under.after, c.col) : at(c.row, c.under.after)));
  const here = at(c.row, c.col);
  const own = code(columnXf(sheet, here, columnAt(model, sheet, here)));
  return own === "General" && !isFormula(c.value) && startXf(sheet, here) === 0 ? besideCode(model, sheet, c) : own;
}

/** Whether the nearest figure over it in its column is a count too, whose format someone chose. */
function amongCounts(sheet: SheetModel, c: New): boolean {
  const from = c.under?.axis === "rows" ? c.under.after : c.row - 1;
  for (let row = from; row > Math.max(0, from - NEAR); row--) {
    const above = sheet.cells.get(row, c.col);
    if (isFilled(above)) return above.formula !== null && givesCount(above.formula.stored);
  }
  return false;
}

/** Its cells as a look names them: a new line's by where the save leaves it, as the look goes once the line is in. */
function rangeOf(c: New, sheet: string, edits: readonly SheetEdit[]): string {
  const moves = linesMoved(edits, sheet);
  const now = (n: number, axis: Under["axis"]): number => {
    if (c.under === undefined) return n;
    return c.under.axis === axis ? anchored(c.under.after, axis, moves) + n - c.under.after : (mapped(n, axis, moves) ?? n);
  };
  const [top, left] = [now(c.row, "rows"), now(c.col, "cols")];
  return formatA1({ top, left, bottom: top + c.rows - 1, right: left }, null);
}

/** One more look, or the one before it a row longer where the count right over it takes the same. */
function add(looks: Look[], one: Look): void {
  const [last, a] = [looks.at(-1), parseA1(one.target.range)];
  const b = last === undefined ? null : parseA1(last.target.range);
  const goesOn =
    a.ok && b?.ok === true && last?.sheet === one.sheet && last.late === one.late &&
    last.target.numberFormat === one.target.numberFormat && last.from.file === one.from.file &&
    b.range.left === a.range.left && b.range.bottom + 1 === a.range.top;
  if (!goesOn) return void looks.push(one);
  const range = formatA1({ ...b.range, bottom: a.range.bottom }, null);
  looks[looks.length - 1] = { ...last, target: { ...last.target, range } };
}

/** The look a new count takes, null where what it takes shows it whole or a look line of the save names its format. */
function lookFor(
  model: WorkbookModel,
  sheet: SheetModel,
  c: New,
  range: string,
  taken: Look | undefined,
  named: ReturnType<typeof namesNumber>,
): Look | null {
  const code = wholeCode(codeTaken(model, sheet, c, taken));
  if (code === null || amongCounts(sheet, c)) return null;
  // A look line on new lines names them by the sheet file's numbers, or, read already, by those the save leaves.
  const typed = formatA1({ top: c.row, left: c.col, bottom: c.row, right: c.col }, null);
  if (named(sheet.name, typed) || named(sheet.name, range)) return null;
  return {
    kind: "look",
    sheet: sheet.name,
    target: { range, numberFormat: code },
    from: { file: c.from.file, lines: c.from.lines, before: "", after: `number ${code} as a count` },
    ...(c.under === undefined ? {} : { late: true }),
  };
}

/** The save's edits with a look for each new count that would show decimals, in the place of the one its line takes. */
export function countLooks(edits: readonly SheetEdit[], model: WorkbookModel): SheetEdit[] {
  const out: Look[] = [];
  const instead = new Set<SheetEdit>();
  const named = namesNumber(edits);
  for (const [name, own] of Map.groupBy(edits, (e) => ("sheet" in e ? e.sheet : ""))) {
    const sheet = model.sheets.find((s) => s.name === name);
    if (sheet === undefined) continue;
    const cells = newCells(own, sheet);
    const now = new Sheet(sheet, cells);
    const looks = own.flatMap((e) => (e.kind === "look" && e.from.file !== "format.md" ? [[e.target.range, e] as const] : []));
    const taken = new Map(looks);
    for (const c of cells.filter((x) => now.counts(x))) {
      const range = rangeOf(c, name, own);
      const had = c.under === undefined ? taken.get(range) : undefined;
      const look = lookFor(model, sheet, c, range, had, named);
      if (look === null) continue;
      if (had?.target.numberFormat !== undefined) instead.add(had);
      add(out, look);
    }
  }
  return out.length === 0 ? [...edits] : [...edits.filter((e) => !instead.has(e)), ...out];
}
