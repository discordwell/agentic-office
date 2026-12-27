// Days a sheet shows as the numbers Excel keeps them by, 46172 for 30 May 2026: a stored day that a script wrote as its
// digits, or a number or formula without a date's format, in a column of dates; and a formula that can come to nothing
// but a day, or picks one of a row of days, wherever it stands. An amount has a format of its own, and a column with other numbers is none of dates.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { figureIn } from "@agentic-office/service/ao/xlsx";
import { formatKind, renderNumber, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, columnNumber } from "@agentic-office/types";
import { inBareRows } from "./book-bare-rows.ts";
import { blocksOf, codeOf, numeric, oldOf, plain, workedValues, type Block } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** The days from 2000 to 2050, as Excel counts them. */
const [FROM, TO] = [36526, 55153];
/** How far a raw day may stand from the days of its column. */
const YEARS = 3;
/** Days, raw ones too, that make a column of dates under a heading that says so; and days beside a raw one without it, as a
 *  list of settings has a few dates and an amount in one column. */
const HEADED = 3;
const DAYS = 4;
/** Cells whose day is given. */
const NAMED = 6;
/** "Day" and "Due date", and not "Loads per day". */
const HEADING = /^(?:.*[^\p{L}])?(?<!(?<!\p{L})(?:per|a|each|every) |\/ ?)(?:date|day|datum|fecha|dato)$|^date\P{L}/iu;

/** What stands before a cell that holds one day, "Date" or "Due date:". */
const LABEL = /^(?:.*[^\p{L}])?(?:date|datum|fecha|dato)\s*:?\s*$/iu;
/** Functions whose value is a day, whatever they read. */
const GIVES_DAY = /^=?(?:DATE|EDATE|EOMONTH|WORKDAY|TODAY|DATEVALUE)\([^()]*\)(?:[+-]\d+)?$/iu;
/** A cell some days on: `B2+30`. */
const DAYS_ON = /^=?\$?([A-Z]{1,3})\$?(\d+)[+-](?:\d+|\$?[A-Z]{1,3}\$?\d+)$/iu;
/** A function that gives back one of the cells it reads: `INDEX(D4:Z4,MATCH(…))`. */
const PICKS = /^=?(?:INDEX|MIN|MAX)(\(.*\))$/iu;

interface Raw {
  readonly cell: CellModel;
  readonly n: number;
}
type Values = ReadonlyMap<CellModel, CellValue>;

const valueOf = (c: CellModel, values: Values): CellValue | null => values.get(c) ?? c.cached;
const isDate = (model: WorkbookModel, c: CellModel): boolean => formatKind(codeOf(model, c)) === "date";

/** The day a cell shows as a number; null for another cell. Digits kept as text show as they are in a date's format too. */
function rawIn(model: WorkbookModel, cell: CellModel, values: Values): number | null {
  const [code, v] = [codeOf(model, cell), valueOf(cell, values)];
  const digits = v?.kind === "text" && /^\s*\d{5}(?:\.\d+)?\s*$/u.test(v.s);
  if (!plain(code) && code !== "0" && !(digits && isDate(model, cell))) return null;
  const n = v?.kind === "number" ? v.n : digits ? Number(v.s) : null;
  return n !== null && n >= FROM && n < TO ? n : null;
}

/** Whether brackets open and close as one, "(A1:A9,MATCH(B1,C1:C9,0))" and not "(A1)-MIN(B1)". */
function isOnePair(text: string): boolean {
  let open = 0;
  return [...text].every((ch, k) => {
    open += ch === "(" ? 1 : ch === ")" ? -1 : 0;
    return open > 0 || k === text.length - 1;
  });
}

/** Whether its formula gives back one cell of a range whose figures are all days. */
function picksDay(model: WorkbookModel, sheet: SheetModel, formula: NonNullable<CellModel["formula"]>): boolean {
  const args = PICKS.exec(formula.stored)?.[1];
  const [ref] = formula.refs;
  if (args === undefined || ref?.kind !== "range" || !isOnePair(args)) return false;
  const { top, bottom, left, right } = ref.range;
  const from = ref.sheet === null ? sheet : model.sheets.find((s) => s.key === ref.sheet);
  const figures = (from?.cells.rowNumbers() ?? []).filter((r) => r >= top && r <= bottom).flatMap((r) => from?.cells.row(r).filter((c) => c.at.col >= left && c.at.col <= right && numeric(model, c)) ?? []);
  return figures.length > 1 && figures.every((c) => isDate(model, c));
}

/** Whether its formula comes to a day and nothing else. */
function countsDays(model: WorkbookModel, sheet: SheetModel, { formula }: CellModel): boolean {
  if (formula === null) return false;
  const text = formula.stored.replaceAll(/\s/gu, "");
  if (GIVES_DAY.test(text) || picksDay(model, sheet, formula)) return true;
  const [, col, row] = DAYS_ON.exec(text) ?? [];
  const from = col === undefined ? undefined : sheet.cells.get(Number(row), columnNumber(col));
  return from !== undefined && isDate(model, from);
}

/** Whether a cell holds a day whatever its column holds: its formula gives one, or the word before it says so. */
function isDay(model: WorkbookModel, sheet: SheetModel, cell: CellModel): boolean {
  const before = cell.at.col > 1 ? sheet.cells.get(cell.at.row, cell.at.col - 1)?.cached : null;
  return countsDays(model, sheet, cell) || (before?.kind === "text" && LABEL.test(before.s));
}

const dayOf = (model: WorkbookModel, n: number): string => {
  const drawn = renderNumber({ kind: "number", n }, Number.isInteger(n) ? "yyyy-mm-dd" : "yyyy-mm-dd hh:mm", model.date1904);
  return "shown" in drawn ? drawn.shown : String(n);
};
const yearOf = (model: WorkbookModel, n: number): number => Number(dayOf(model, n).slice(0, 4));

interface List {
  readonly raws: readonly Raw[];
  /** The one format of its other days; null where they have several, or are words. */
  readonly code: string | null;
  /** Its other days are words, "30 April 2026". */
  readonly words: boolean;
}

/** The raw days of a column between two blank rows: all where the rest of it says that it holds days, else those that are `sure`. */
function listIn(model: WorkbookModel, sheet: SheetModel, raws: readonly Raw[], sure: readonly Raw[], [first, last]: Block, values: Values): List | null {
  const col = raws[0]?.cell.at.col ?? 0;
  const cells = new Set(raws.map((r) => r.cell));
  const rest = Array.from({ length: last - first + 1 }, (_, k) => sheet.cells.get(first + k, col)).flatMap((c) => (c === undefined || c.input.kind === "empty" || cells.has(c) ? [] : [c]));
  const [codes, years] = [new Set<string>(), new Set<number>()];
  let [days, words] = [0, 0];
  let head = "";
  for (const c of rest) {
    const v = valueOf(c, values);
    if (v?.kind === "text") {
      if (figureIn(v.s) === "date") {
        days++;
        const [year = 0] = (v.s.match(/\d{4}|\d{2}$/u) ?? []).map(Number);
        years.add(year < 100 ? 2000 + year : year);
      } else if (head === "" && days === 0) head = v.s.trim();
      else words++;
    } else if (numeric(model, c) || v?.kind === "number") {
      if (!isDate(model, c)) return sure.length === 0 ? null : { raws: sure, code: null, words: false };
      days++;
      codes.add(codeOf(model, c));
      if (v?.kind === "number") years.add(yearOf(model, v.n));
    }
  }
  const dates = words <= days + raws.length && (days >= DAYS || (HEADING.test(head) && days + raws.length >= HEADED));
  const [low, high] = [Math.min(...years) - YEARS, Math.max(...years) + YEARS];
  const near = ({ n }: Raw): boolean => years.size === 0 || (yearOf(model, n) >= low && yearOf(model, n) <= high);
  const mine = raws.filter((r) => sure.includes(r) || (dates && near(r)));
  const [code = null] = codes;
  return mine.length === 0 ? null : { raws: mine, code: codes.size === 1 ? code : null, words: codes.size === 0 && days > 0 };
}

function finding(model: WorkbookModel, sheet: SheetModel, lists: readonly List[]): Finding[] {
  const raws = lists.flatMap((l) => l.raws).toSorted((a, b) => a.cell.at.row - b.cell.at.row || a.cell.at.col - b.cell.at.col);
  if (raws.length === 0) return [];
  const many = raws.length > 1;
  const said = raws.slice(0, NAMED).map(({ cell, n }) => `${many ? `${columnLetters(cell.at.col)}${cell.at.row}'s ` : ""}${n} is ${dayOf(model, n)}`);
  const them = many ? "them" : "it";
  const codes = new Set(lists.map((l) => l.code));
  const [code] = codes;
  const form = codes.size === 1 && code != null ? `, \`${code}\`` : "";
  const texts = raws.filter(({ cell }) => cell.input.kind === "text").length;
  const written = `${many ? "dates" : "a date"} (openpyxl: a datetime.${raws.every((r) => Number.isInteger(r.n)) ? "date" : "datetime"}, not a string)`;
  return [{
    key: `rawday ${sheet.name}`,
    at: cellsOn(sheet.name, raws.map((r) => r.cell.at)),
    seen: `${many ? "show days as the numbers Excel keeps them by" : "shows a day as the number Excel keeps it by"}: ${raws.length > NAMED ? `${said.join(", ")} and ${raws.length - NAMED} more` : listed(said)}${raws.some(({ cell }) => cell.formula !== null) ? ". Excel shows the number; LibreOffice, and so ao look, makes a date of a formula's by itself" : ""}`,
    fix: lists.every((l) => l.words) ? `Write ${them} as the other days of ${lists.length > 1 ? "their columns" : many ? "their column" : "its column"} are written`
      : texts === raws.length ? `Write ${them} as ${written}${form === "" ? "" : `, in the column's format${form}`}`
      : texts > 0 ? `Write the texts among them as ${written}, and give the others a date's number format${form === "" ? "" : `, the column's own${form}`}`
      : `Give ${them} a date's number format${form === "" ? "" : `, the column's own${form}`}`,
    rank: 1,
  }];
}

/** Whether a formula without a value may come to a raw day: it gives one, or its column holds dates. */
function unknown(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => {
    const cells = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r));
    const bare = cells.filter((c) => c.formula !== null && c.cached === null && plain(codeOf(model, c)));
    if (bare.length === 0) return false;
    const cols = new Set(cells.filter((c) => numeric(model, c) && isDate(model, c)).map((c) => c.at.col));
    return bare.some((c) => cols.has(c.at.col) || countsDays(model, sheet, c));
  });
}

/** The raw days of each sheet, but those the old file showed so and those that lost their format, which are named as such. */
export async function rawDays(look: BookLook): Promise<Finding[]> {
  const { was, now } = look;
  const none: Values = new Map();
  const values = unknown(now.model) ? await workedValues(look) : none;
  const bare = inBareRows(look);
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet) => {
    const raws = sheet.cells.rowNumbers().flatMap((r) =>
      sheet.cells.row(r).flatMap((cell): Raw[] => {
        const n = rawIn(now.model, cell, values);
        return n === null ? [] : [{ cell, n }];
      }),
    );
    if (raws.length === 0) return [];
    const block = blocksOf(sheet);
    const old = olds.get(sheet);
    const twin = old === undefined || was === null ? null : oldOf(old, sheet);
    const wasDay = (cell: CellModel): boolean => {
      const c = twin?.(cell);
      return c !== undefined && was !== null && isDate(was.model, c) && c.cached?.kind === "number";
    };
    const isNew = ({ cell }: Raw): boolean => {
      if (cell.input.kind !== "text" && bare(sheet, cell.at.row)) return false;
      const c = twin?.(cell);
      if (c === undefined || was === null) return true;
      const unformatted = isDate(was.model, c) && c.cached !== null && cell.cached !== null && JSON.stringify(c.input) === JSON.stringify(cell.input);
      if (cell.input.kind !== "text" && (c.input.kind === "text" || unformatted)) return false;
      return rawIn(was.model, c, none) === null && !(c.formula !== null && c.cached === null && plain(codeOf(was.model, c)));
    };
    const lists = [...Map.groupBy(raws, ({ cell }) => `${cell.at.col} ${block(cell.at.row)[0]}`).values()].flatMap((all): List[] => {
      const list = listIn(now.model, sheet, all, all.filter(({ cell }) => isDay(now.model, sheet, cell) || wasDay(cell)), block(all[0]?.cell.at.row ?? 0), values);
      const mine = list?.raws.filter(isNew) ?? [];
      return list === null || mine.length === 0 ? [] : [{ ...list, raws: mine }];
    });
    return finding(now.model, sheet, lists);
  });
}
