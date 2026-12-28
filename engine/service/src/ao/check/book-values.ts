// What a changed workbook's cells show: formulas that hold no value for a program that does not calculate, or one that
// is not what they come to; a formula that is a typed number now; a number whose format went, a date that shows as 46510.
import { formatA1, type CellAt } from "@agentic-office/types";
import type { CellValue } from "@agentic-office/contracts";
import { isFilled, shownText } from "../../core/regions/index.ts";
import { cellWith } from "../../core/sml/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "../xlsx/areas.ts";
import { isGap } from "../xlsx/gaps.ts";
import { unvalued } from "../xlsx/unvalued.ts";
import { readsLost } from "./book-lost-sheets.ts";
import { richValues } from "./book-parts.ts";
import { partedCells } from "./book-parted.ts";
import { cellNow, sameRow, type Sheets } from "./book-shifted.ts";
import { colsNow, rowsNow } from "./book-rows.ts";
import { wordsOver } from "./label-says.ts";
import { sheetsNow, type BookRead } from "./book-things.ts";
import { placeOf } from "./lines.ts";
import { cut, listed, type Finding } from "./things.ts";

const NAMED = 3;
const one = ({ row, col }: { readonly row: number; readonly col: number }): string =>
  formatA1({ top: row, bottom: row, left: col, right: col }, null);
const some = (areas: readonly string[]): string =>
  `${areas.length > NAMED ? areas.slice(0, NAMED).join(", ") : listed(areas)}${areas.length > NAMED ? ` and ${areas.length - NAMED} more` : ""}`;
const inAreas = (cells: readonly CellModel[]): string => some(areasOf(cells.map((c) => c.at)).map((a) => formatA1(a, null)));

interface Pair {
  readonly old: CellModel;
  readonly now: CellModel;
}

function pairs(x: Sheets, s: SheetModel, to: SheetModel): Pair[] {
  return [...x.rows(s).now].flatMap(([r, row]) =>
    sameRow(x, s, to, r, row)
      ? s.cells.row(r).flatMap((old): Pair[] => {
          const now = cellNow(x, s, to, row, old.at.col);
          return now === undefined ? [] : [{ old, now }];
        })
      : [],
  );
}

const isTyped = (c: CellModel | undefined): boolean => c?.formula === null && c.input.kind === "number";

/** The numbers typed in cells. */
const numbersOf = (cells: readonly CellModel[]): number[] => cells.flatMap((c) => (c.input.kind === "number" ? [c.input.n] : []));

/** Months that moved on by one: the formula of the last stands where it stood, and the cell before it, typed as those before the last are, was typed too. */
const movedOn = (was: SheetModel, s: SheetModel, { old, now }: Pair): boolean =>
  isTyped(was.cells.get(now.at.row, now.at.col)) && s.cells.get(old.at.row, old.at.col)?.formula?.stored === old.formula?.stored;

/** A month put after the last, which takes over its formula: the last one is typed now, as the one before it was. */
function handedOn(was: SheetModel, s: SheetModel, { old, now }: Pair): boolean {
  const [before, next] = [was.cells.get(old.at.row, old.at.col - 1), s.cells.get(now.at.row, now.at.col + 1)];
  return isTyped(before) && next?.formula?.stored === old.formula?.stored && !isFilled(was.cells.get(old.at.row, old.at.col + 1));
}

const colsRead = (c: CellModel): string[] => (c.formula?.refs ?? []).flatMap((r) => (r.kind === "cell" || r.kind === "range" ? [`${r.sheet ?? ""} ${r.range.left}`] : []));
/** A column under a heading of its own where the formulas stood: a new one beside it reads what they read. */
function madeWay(was: SheetModel, s: SheetModel, { old, now }: Pair): boolean {
  const read = colsRead(old);
  const goesOn = (c: CellModel): boolean => !isFilled(was.cells.get(old.at.row, c.at.col)) && read.every((x) => colsRead(c).includes(x));
  return read.length > 0 && s.cells.row(now.at.row).some(goesOn) && wordsOver(was, old.at) !== wordsOver(s, now.at);
}

/** Formulas that hold typed numbers now. */
function typedOver(x: Sheets, model: WorkbookModel, was: SheetModel, s: SheetModel, all: readonly Pair[]): Finding[] {
  const over = all.filter((p) => p.old.formula !== null && p.old.role === "own" && isTyped(p.now) && !movedOn(was, s, p) && !handedOn(was, s, p) && !madeWay(was, s, p));
  const parted = partedCells(x, model, was, s, over);
  const typed = over.filter((p) => !parted.cells.has(p.now));
  const [first] = typed;
  if (first === undefined) return [...parted.findings];
  const n = typed.length;
  return [
    ...parted.findings,
    {
      key: `typed over ${s.name}`,
      at: `sheet "${s.name}", ${inAreas(typed.map((p) => p.now))}`,
      seen: `${n === 1 ? "a typed number stands" : `${n} typed numbers stand`} where ${n === 1 ? "the formula" : "formulas like"} \`=${first.old.formula?.stored ?? ""}\` ${n === 1 ? "was" : "were"}: ${n === 1 ? "it stays" : "they stay"} as ${n === 1 ? "it is" : "they are"} when the figures behind ${n === 1 ? "it" : "them"} change`,
      fix: `Have ${n === 1 ? "a formula reckon it" : "formulas reckon them"}, or say in your reply why ${n === 1 ? "it is a number" : "they are numbers"} now`,
      rank: 1,
      typed: numbersOf(typed.map((p) => p.now)),
      places: typed.map((p) => placeOf(`sheet "${was.name}"`, one(p.old.at))),
    },
  ];
}

/** Numbers that lost the format that made them a date, a price or a share, but where a plain one stood at the same address. */
function unformatted(x: Sheets, now: WorkbookModel, was: SheetModel, s: SheetModel, all: readonly Pair[]): Finding[] {
  const code = (m: WorkbookModel, c: CellModel): string => m.styles.xf(c.xf)?.code ?? "General";
  // A number of Excel's own that ao holds no code for, as those of another language's dates, is a format all the same.
  const bares = (c: CellModel): boolean => code(now, c) === "General" && [0, undefined].includes(now.styles.xf(c.xf)?.numFmtId);
  const bare = all.flatMap((p) => {
    if (!bares(p.now) || code(x.was, p.old) === "General") return [];
    const there = was.cells.get(p.now.at.row, p.now.at.col);
    if (there !== undefined && code(x.was, there) === "General" && JSON.stringify(there.input) === JSON.stringify(p.now.input)) return [];
    if (JSON.stringify(p.old.input) !== JSON.stringify(p.now.input) || p.old.cached?.kind !== "number") return [];
    const [a, b] = [shownText(p.old, x.was).shown, p.now.cached === null ? null : shownText(p.now, now).shown];
    return a === b || b === null ? [] : [{ ...p, a, b }];
  });
  const [first] = bare;
  if (first === undefined) return [];
  return [
    {
      key: `unformatted ${s.name}`,
      at: `sheet "${s.name}", ${inAreas(bare.map((p) => p.now))}`,
      seen: bare.length === 1 ? `it showed "${first.a}" and shows "${first.b}" now, as its number format is gone` : `${one(first.now.at)} showed "${first.a}" and shows "${first.b}" now, and so ${bare.length === 2 ? "does 1 more cell that lost its" : `do ${bare.length - 1} more cells that lost their`} number format`,
      fix: bare.length === 1 ? "Give it the number format it had" : "Give them the number format they had",
      rank: 1,
    },
  ];
}

export function cellFindings(x: Sheets, now: WorkbookModel): Finding[] {
  return [...x.now].flatMap(([s, to]) => {
    if (s.kind !== "worksheet" || to.kind !== "worksheet") return [];
    const all = pairs(x, s, to);
    return [...typedOver(x, now, s, to, all), ...unformatted(x, now, s, to, all)];
  });
}

export interface Worked {
  readonly at: CellAt;
  readonly was: CellValue | null;
  readonly now: CellValue;
  /** The value it stored was none of its own: the program that saved the file could not work it out. */
  readonly unworked?: boolean;
}

/** Whether a formula may well give an empty text, as `=IF(A2="","",B2*C2)` does. */
const mayBeEmpty = (c: CellModel): boolean => c.formula?.stored.includes('""') === true;

/** What to do about formulas with no stored value that ao works out none of. */
export const EXCEL_FILLS = "Open it in Excel and save it, or say in your reply that Excel fills them when it opens the file";
/** The same where some of them read themselves, by way of others or straight. */
export const CIRCLE_FIRST = "Mend the circle that some of them run in first, as it gives them no value; then run ao check on it with --values, which stores what ao works out";
/** What to do about them: ao stores those it works out, `n` of all `of`; null where the engine did not finish, and may the next time, which says nothing of how many. `isRound`: whether some run in a circle. */
function storing(n: number | null, of: number, isRound: boolean): string {
  if (isRound) return CIRCLE_FIRST;
  if (n === null) return "Run ao check on it with --values, which stores what ao works out; Excel fills the rest when it opens the file";
  if (n === of) return "Run ao check on it with --values, which works them out and stores them";
  if (n * 2 < of) return EXCEL_FILLS;
  return `Run ao check on it with --values, which works out ${n} of them and stores ${n === 1 ? "it" : "them"}; Excel fills the rest when it opens the file`;
}

/**
 * Formulas with no stored value where the old workbook's held some, or where there is no old one: those with something to show.
 * One that comes to an empty text is rightly shown empty, and one that may is no reason to speak, but counted where
 * others are. `worked`: what ao works out for those with no value; null where the engine did not finish. `isRound`: whether
 * some of them read themselves, by way of others or straight.
 */
export function valueless(was: WorkbookModel | null, now: WorkbookModel, worked: readonly Worked[] | null, isRound: boolean): Finding[] {
  const key = (sheet: string | undefined, at: CellAt): string => `${sheet} ${at.row},${at.col}`;
  const comes = new Map((worked ?? []).map((w) => [key(now.sheets.find((s) => s.key === w.at.sheet)?.name, w.at), w.now] as const));
  const isEmpty = (c: CellModel, s: SheetModel): boolean => {
    const v = comes.get(key(s.name, c.at));
    return v?.kind === "text" && v.s.trim() === "";
  };
  const isKnown = (c: CellModel, s: SheetModel): boolean => comes.has(key(s.name, c.at)) && !isEmpty(c, s);
  const isShown = (c: CellModel, s: SheetModel): boolean => isKnown(c, s) || (!mayBeEmpty(c) && !isEmpty(c, s));
  const [stood, bare] = was === null ? [0, null] : [unvalued(was, isShown).count, unvalued(was)];
  // Where the old file held no value at all, more formulas without one are no news.
  if (unvalued(now, isShown).count <= stood || (bare !== null && bare.count > 0 && bare.count === bare.of)) return [];
  // Where none holds one, all are counted, and so all are named: those that come to an empty text too.
  const [every, meant] = [unvalued(now), unvalued(now, (c, s) => !isEmpty(c, s))];
  const all = every.count === every.of;
  const { count, of, areas } = all ? every : meant;
  const how = !all ? `${count} of ${of} formulas hold no stored value${count < every.count ? ` where ${count === 1 ? "it comes" : "they come"} to something` : ""}` : of === 1 ? "the workbook's one formula holds no stored value" : `none of the ${of} formulas holds a stored value`;
  return [
    {
      key: "no stored values",
      at: `the workbook, ${some(areas)}`,
      seen: `${how}: a preview, a phone or a program that does not calculate shows ${count === 1 ? "it" : "them"} empty, until Excel has saved the file`,
      fix: storing(worked === null ? null : unvalued(now, all ? (c, s) => comes.has(key(s.name, c.at)) : isKnown).count, count, isRound),
      rank: 3,
    },
  ];
}

const shows = (v: CellValue, c: CellModel | undefined, m: WorkbookModel): string => {
  if (v.kind === "error") return v.e;
  return c === undefined ? "" : shownText(cellWith(c, { cached: v }), m).shown;
};

/** What each sheet of the workbook was. */
const oldSheets = (was: WorkbookModel | null, now: WorkbookModel): ReadonlyMap<SheetModel, SheetModel> => new Map(was === null ? [] : [...sheetsNow(was, now)].map(([old, s]) => [s, old] as const));
const turned = (m: ReadonlyMap<number, number>): Map<number, number> => new Map([...m].map(([from, to]) => [to, from] as const));

/**
 * Whether a cell came to an error in the old workbook too, or may have: the one at its address, the one it was before
 * rows or columns moved, or one that reads the same cells from where it stands, showed one, or the same formula stood
 * there with no value stored.
 */
function erredBefore(was: WorkbookModel | null, now: WorkbookModel): (s: SheetModel, c: CellModel) => boolean {
  const from = oldSheets(was, now);
  const known = new Map<SheetModel, (c: CellModel) => boolean>();
  const on = (s: SheetModel): ((c: CellModel) => boolean) => {
    const old = from.get(s);
    if (old === undefined) return () => false;
    const erred = new Set(old.cells.rowNumbers().flatMap((r) => old.cells.row(r).flatMap((c) => (c.cached?.kind === "error" && c.formula !== null ? [c.formula.relative] : []))));
    const lines = rowsNow(old, s);
    const [rows, cols] = [turned(lines.now), turned(colsNow(old, s, lines).now)];
    const stood = (there: CellModel | undefined, c: CellModel): boolean =>
      there?.cached?.kind === "error" || (there?.cached === null && there.formula !== null && there.formula.stored === c.formula?.stored);
    return (c) => {
      const [row, col] = [rows.get(c.at.row), cols.get(c.at.col)];
      return stood(old.cells.get(c.at.row, c.at.col), c) || (c.formula !== null && erred.has(c.formula.relative)) || (row !== undefined && col !== undefined && stood(old.cells.get(row, col), c));
    };
  };
  return (s, c) => {
    const is = known.get(s) ?? on(s);
    known.set(s, is);
    return is(c);
  };
}

/**
 * The cells that show an error, but those that showed one before. `was`: null where no old workbook is known. A picture
 * placed in a cell is none, nor is another value with a part of its own, as a stock's: Excel stores #VALUE! there for the
 * programs that do not know it.
 */
export function newErrors(was: WorkbookModel | null, { doc, model: now }: BookRead): { readonly sheet: SheetModel; readonly cell: CellModel; readonly error: string }[] {
  const [before, lost, rich] = [erredBefore(was, now), readsLost(now), richValues(doc)];
  const shownElse = (c: CellModel): boolean => c.vm !== null && (rich.get(c.vm)?.kind ?? "_error") !== "_error";
  return now.sheets.flatMap((sheet) =>
    sheet.cells.rowNumbers().flatMap((r) =>
      sheet.cells.row(r).flatMap((cell) =>
        cell.cached?.kind === "error" && !shownElse(cell) && !isGap(cell, cell.cached.e) && !before(sheet, cell) && !lost(cell) ? [{ sheet, cell, error: cell.cached.e }] : [],
      ),
    ),
  );
}

/** What is left of a sum that comes to nothing, 0.0000000000073 in one program and 0 in another, is no other value. */
const CRUMB = 1e-8;
const isCrumb = ({ was, now }: Worked): boolean => was?.kind === "number" && now.kind === "number" && (was.n === 0 || now.n === 0) && Math.abs(was.n - now.n) < CRUMB;

/** Formulas whose stored value is not what they come to since what they read changed, and those that come to an error now. */
export function staleFindings(was: WorkbookModel | null, now: WorkbookModel, worked: readonly Worked[]): Finding[] {
  const [before, lost] = [erredBefore(was, now), readsLost(now)];
  const sheetOf = (w: Worked): SheetModel | undefined => now.sheets.find((s) => s.key === w.at.sheet);
  const nameOf = (w: Worked): string => sheetOf(w)?.name ?? "";
  const stood = (w: Worked): boolean => {
    const [s, c] = [sheetOf(w), cellOf(w)];
    return s !== undefined && c !== undefined && before(s, c);
  };
  const cellOf = (w: Worked): CellModel | undefined => sheetOf(w)?.cells.get(w.at.row, w.at.col);
  const place = (w: Worked): string => `${nameOf(w)}!${one(w.at)}`;
  const cause = worked.some((w) => lost(cellOf(w)));
  const ofIt = (w: Worked): boolean => cause && w.now.kind === "error" && w.now.e === "#REF!" && cellOf(w)?.formula?.stored.includes("#REF!") !== true;
  const errors = worked.filter((w) => w.now.kind === "error" && w.was?.kind !== "error" && !isGap(cellOf(w), w.now.e) && !stood(w) && !ofIt(w));
  const from = oldSheets(was, now);
  const others = worked.filter((w) => w.was !== null && w.now.kind !== "error" && !isCrumb(w));
  const stale = others.filter((w) => w.unworked !== true);
  const heldBefore = (w: Worked): CellValue | null => {
    const s = sheetOf(w);
    return (s === undefined ? null : from.get(s)?.cells.get(w.at.row, w.at.col)?.cached) ?? null;
  };
  const undone = others.filter((w) => w.unworked === true && JSON.stringify(heldBefore(w)) !== JSON.stringify(w.was));
  const [bad] = errors;
  const [old] = stale;
  const [first] = undone;
  const asBefore = errors.every((w) => {
    const s = sheetOf(w);
    const [then, c] = [s === undefined ? null : from.get(s)?.cells.get(w.at.row, w.at.col)?.formula, cellOf(w)?.formula];
    return then != null && then.stored === c?.stored;
  });
  return [
    ...(bad === undefined ? [] : [
      {
        ...{ key: `comes to an error ${place(bad)}`, at: some(errors.map(place)), rank: 1 as const },
        seen: `${errors.length === 1 ? "its formula comes" : "their formulas come"} to ${shows(bad.now, undefined, now)}${cellOf(bad)?.formula === null ? "" : `, \`=${cut(cellOf(bad)?.formula?.stored ?? "", 80)}\``}`,
        fix: asBefore ? `${errors.length === 1 ? "The formula is" : "The formulas are"} as before and what ${errors.length === 1 ? "it reads" : "they read"} is not: mend that` : `Mend ${errors.length === 1 ? "the formula" : "the formulas"}`,
      },
    ]),
    ...(old === undefined || old.was === null ? [] : [
      {
        ...{ key: "stale values", at: some(stale.map(place)), rank: 1 as const },
        seen: `${place(old)} shows "${shows(old.was, cellOf(old), now)}" and comes to "${shows(old.now, cellOf(old), now)}"${stale.length > 1 ? `; ${stale.length - 1} more hold a value from before the change too` : ", since what it reads changed"}`,
        fix: "Run ao check on it with --values, which works them out and stores them",
      },
    ]),
    ...(first === undefined || first.was === null ? [] : [
      {
        ...{ key: "not worked out", at: some(undone.map(place)), rank: 1 as const },
        seen: `${place(first)} shows "${shows(first.was, cellOf(first), now)}" and comes to "${shows(first.now, cellOf(first), now)}", as the program that saved the file could not work it out${undone.length > 1 ? `; ${undone.length - 1} more as well` : ""}`,
        fix: `${undone.length === 1 ? "The formula is" : "The formulas are"} right: run ao check on the file with --values after its last save by LibreOffice, and it stores ${undone.length === 1 ? "its value" : "their values"}`,
      },
    ]),
  ];
}
