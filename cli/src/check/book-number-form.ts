// Texts that a change turned into numbers, "R 187 750" or "12,50 €" as a script cleans them, and left without the
// number format of their column: 187750 among prices, 46510 among dates.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, shownText } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Numbers beside it that show what a column's form is, for a text with a mark of its kind and for bare digits. */
const MARKED = 2;
const BARE = 3;
/** Places named: which cells were texts is seen nowhere on the sheet. */
const PLACES = 12;

/** The words of money: signs, three letters of a currency's code, and the short names that stand for one. */
const MONEY = /(?<!\p{L})(?:(?:US|A|C|NZ|HK|S)?\p{Sc}|[A-Z]{3}|R|Rs|RM|kr|Kr|Fr|Ft|lei|zł|Kč)(?!\p{L})\.?/gu;
const moneyIn = (text: string): string[] => (text.match(MONEY) ?? []).map((m) => m.replace(".", ""));
const DIGITS = /^[\d\s.,'’]+$/u;
const near = (a: number, b: number): boolean => Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a));

/** What a text says it is, where `n` is that same number; null where the text says something else. */
function amount(text: string, n: number): "marked" | "bare" | null {
  const bare = text.replace(MONEY, "").replace(/[,.]\s*[-–]+\s*$/u, "").trim();
  const digits = bare.replace(/^[-–−(]\s*|\s*[-−)%]$/gu, "").trim();
  if (!DIGITS.test(digits)) return null;
  const tight = digits.replace(/[\s'’]/gu, "");
  const reads = [tight.replaceAll(",", ""), tight.replaceAll(".", "").replace(",", ".")].map(Number);
  const size = Math.abs(n) * (bare.endsWith("%") ? 100 : 1);
  if (!reads.some((x) => near(x, size))) return null;
  return bare === text.trim() && !bare.endsWith("%") && /^\d+$/u.test(digits) ? "bare" : "marked";
}

const DAY = 86_400_000;
/** Whether a text names the day a serial number is: its day and its year are among the text's numbers. */
function sameDay(text: string, n: number, date1904: boolean): boolean {
  const day = new Date(Date.UTC(date1904 ? 1904 : 1899, date1904 ? 0 : 11, date1904 ? 1 : 30) + Math.floor(n) * DAY);
  if (Number.isNaN(day.getTime())) return false;
  const numbers = (text.match(/\d+/gu) ?? []).map(Number);
  return numbers.includes(day.getUTCDate()) && (numbers.includes(day.getUTCFullYear()) || numbers.includes(day.getUTCFullYear() % 100));
}

interface Turned {
  readonly cell: CellModel;
  readonly text: string;
  readonly n: number;
}

/** The texts of the old sheet that are typed numbers in the new one, by the new one's column. */
function turnedIn(old: SheetModel, sheet: SheetModel): Map<number, Turned[]> {
  const rows = rowsNow(old, sheet);
  const cols = colsNow(old, sheet, rows);
  const turned = [...rows.now].flatMap(([r, row]) =>
    old.cells.row(r).flatMap((c): Turned[] => {
      const cell = sheet.cells.get(row, cols.now.get(c.at.col) ?? c.at.col);
      return c.input.kind === "text" && c.formula === null && cell?.formula === null && cell.input.kind === "number" ? [{ cell, text: c.input.s, n: cell.input.n }] : [];
    }),
  );
  return Map.groupBy(turned, (t) => t.cell.at.col);
}

const codeOf = (model: WorkbookModel, c: CellModel): string => model.styles.xf(c.xf)?.code ?? "General";
const plain = (code: string): boolean => ["general", "text"].includes(formatKind(code));
/** A number, or a formula in a form that comes to one or whose value the file does not hold; a plain total tells no form. */
const numeric = (model: WorkbookModel, c: CellModel): boolean =>
  c.input.kind === "number" || (c.formula !== null && !plain(codeOf(model, c)) && (c.cached === null || c.cached.kind === "number"));
/** Whether a text in one money would stand as another: "12,50 €" among prices in dollars. */
const otherMoney = (text: string, shown: string): boolean => {
  const [was, is] = [moneyIn(text), moneyIn(shown)];
  return was.length > 0 && is.length > 0 && !was.some((m) => is.includes(m));
};

/** The rows around `row` down to the next blank one on either side. */
function block(sheet: SheetModel, row: number): readonly [number, number] {
  const filled = (r: number): boolean => sheet.cells.row(r).some(isFilled);
  let [first, last] = [row, row];
  while (first > 1 && filled(first - 1)) first--;
  while (filled(last + 1)) last++;
  return [first, last];
}

/** Turned cells of one column that lack the one form its other numbers have. */
interface Bare {
  readonly cells: readonly CellModel[];
  readonly text: string;
  /** What the first of them shows, and would show in that form. */
  readonly shows: string;
  readonly would: string;
  readonly code: string;
}

function bareIn(model: WorkbookModel, sheet: SheetModel, mine: readonly Turned[], [first, last]: readonly [number, number]): Bare[] {
  const [some] = mine;
  if (some === undefined) return [];
  const { col } = some.cell.at;
  const own = new Set(mine.map((t) => t.cell));
  const numbers = sheet.cells.rowNumbers().flatMap((r) => {
    const c = r >= first && r <= last ? sheet.cells.get(r, col) : undefined;
    return c !== undefined && numeric(model, c) ? [c] : [];
  });
  // A plain number over them all is their heading, a year.
  const others = numbers.slice(numbers.findIndex((c) => own.has(c) || !plain(codeOf(model, c)))).filter((c) => !own.has(c));
  const [other] = others;
  if (other === undefined) return [];
  const [code, kind] = [codeOf(model, other), formatKind(codeOf(model, other))];
  const as = (t: Turned, c: CellModel): string => shownText({ ...t.cell, xf: c.xf }, model).shown;
  const bare = mine.flatMap((t) => {
    const says = kind === "date" ? (sameDay(t.text, t.n, model.date1904) ? "marked" : null) : amount(t.text, t.n);
    const is = codeOf(model, t.cell);
    const lacks = plain(is) || (kind === "date" && formatKind(is) === "date");
    return says !== null && lacks && others.length >= (says === "marked" ? MARKED : BARE) && as(t, t.cell) !== as(t, other) && !otherMoney(t.text, as(t, other)) ? [t] : [];
  });
  const [one] = bare;
  if (one === undefined || plain(code) || others.some((c) => as(one, c) !== as(one, other))) return [];
  return [{ cells: bare.map((t) => t.cell), text: one.text, shows: as(one, one.cell), would: as(one, other), code }];
}

/** One line for a sheet, with the format of each column. */
function finding(sheet: SheetModel, all: readonly Bare[]): Finding[] {
  const [one] = all;
  const first = one?.cells[0];
  if (one === undefined || first === undefined) return [];
  const cells = all.flatMap((b) => b.cells);
  const many = cells.length > 1;
  const codes = new Map(all.map((b) => [b.code, columnLetters(b.cells[0]?.at.col ?? 1)] as const));
  const named = [...codes].map(([code, col]) => `\`${code}\`${codes.size > 1 ? ` in ${col}` : ""}`);
  return [{
    key: `numberform ${sheet.name} ${one.text}`,
    at: cellsOn(sheet.name, cells.map((c) => c.at), PLACES),
    seen: `${many ? "numbers now, which were text, without the number format of the others in their column" : "a number now, which was text, without the number format of the others in its column"}: ${columnLetters(first.at.col)}${first.at.row} shows "${one.shows}" and would show "${one.would}" with it`,
    fix: `Give ${many ? "them their" : "it its"} column's format, ${listed(named)}`,
    rank: 1,
  }];
}

/** The numbers a change made of texts that stand without their column's number format. */
export function plainNumbers({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => {
    const turned = turnedIn(old, sheet);
    if (turned.size === 0) return [];
    const bare = [...turned].toSorted(([a], [b]) => a - b).flatMap(([, cells]) =>
      [...Map.groupBy(cells, (t) => block(sheet, t.cell.at.row).join(":")).values()].flatMap((on) => bareIn(now.model, sheet, on, block(sheet, on[0]?.cell.at.row ?? 1))),
    );
    return finding(sheet, bare);
  });
}
