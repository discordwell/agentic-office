// A sheet put into a workbook beside others of its kind, July beside April, May and June, as a script makes it from the
// last of them: a title on it that still names the month before, a formula that carries on from the sheet that the last
// one carries on from, a row of a summary that reads another sheet than the one it names, and a summary with each of the
// others and not the new one. What the others do alike shows what is meant; nothing on the sheet looks wrong.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { codeOf } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Texts in the same cells from which on two sheets are of a kind, and the share of each one's texts that they are. */
const TEXTS = 5;
const ALIKE = 0.6;
/** Sheets of a kind that show how the next one is made. */
const KIN = 2;
/** The words a line quotes of a title. */
const QUOTED = 60;

const cellsIn = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter(isFilled));
const textOf = (c: CellModel | undefined): string | null => (c?.input.kind === "text" && c.formula === null ? c.input.s : null);
const a1 = ({ at }: CellModel): string => `${columnLetters(at.col)}${at.row}`;

const MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
const wordsOf = (t: string): string[] => t.toLowerCase().match(/\p{L}+|\p{N}+/gu) ?? [];
/** The months a text names, whole or by three letters, as 0 to 11. */
const monthsIn = (t: string): number[] =>
  wordsOf(t).flatMap((w) => {
    const k = MONTHS.findIndex((m) => w === m || (w.length >= 3 && w.length <= 4 && (w === m.slice(0, 3) || w === "sept") && m.startsWith(w.slice(0, 3))));
    return k < 0 ? [] : [k];
  });
/** Whether the words of a sheet's name stand in a text one after the other, or the text names the one month that the name does. */
function names(text: string, sheet: SheetModel): boolean {
  const [own, all] = [wordsOf(sheet.name), wordsOf(text)];
  if (own.length > 0 && all.some((_, k) => own.every((w, j) => all[k + j] === w))) return true;
  const [month, ...more] = monthsIn(sheet.name);
  const year = own.find((w) => /^(?:19|20)\d\d$/u.test(w));
  return month !== undefined && more.length === 0 && monthsIn(text).includes(month) && (year === undefined || !all.some((w) => /^(?:19|20)\d\d$/u.test(w) && w !== year));
}

interface Next {
  readonly sheet: SheetModel;
  /** The others of its kind that stood there before, in the order of the tabs. */
  readonly kin: readonly SheetModel[];
}

function nextSheets(now: WorkbookModel, kept: ReadonlySet<SheetModel>): Next[] {
  const texts = (s: SheetModel): Map<string, string> => new Map(cellsIn(s).flatMap((c) => ((t) => (t === null ? [] : [[a1(c), t] as const]))(textOf(c))));
  const put = now.sheets.filter((s) => s.kind === "worksheet" && !kept.has(s));
  if (put.length === 0) return [];
  const olds = now.sheets.filter((s) => s.kind === "worksheet" && kept.has(s)).map((s) => [s, texts(s)] as const);
  return put.flatMap((sheet) => {
    const own = texts(sheet);
    const kin = olds.flatMap(([s, of]) => {
      const same = [...own].filter(([at, t]) => of.get(at) === t).length;
      return same >= TEXTS && same >= ALIKE * own.size && same >= ALIKE * of.size ? [s] : [];
    });
    return kin.length === 0 ? [] : [{ sheet, kin }];
  });
}

/** What names a sheet in a cell of its own: its words, or the month of the day it holds. */
function saysSheet(model: WorkbookModel, cell: CellModel | undefined, sheet: SheetModel): boolean {
  if (cell === undefined || cell.formula !== null) return false;
  if (cell.input.kind === "text") return names(cell.input.s, sheet);
  if (cell.input.kind !== "number" || formatKind(codeOf(model, cell)) !== "date") return false;
  const day = new Date(Date.UTC(1899, 11, 30) + cell.input.n * 86_400_000);
  const [month] = monthsIn(sheet.name);
  return month !== undefined && day.getUTCMonth() === month && names(`${MONTHS[month] ?? ""} ${day.getUTCFullYear()}`, sheet);
}

/** A title, a date or a chart's title that names the sheet it stands on in each of the others, and another one here. */
function namesAnother(model: WorkbookModel, { sheet, kin }: Next): Finding[] {
  if (kin.length < KIN) return keepsTitle({ sheet, kin });
  const cells = cellsIn(sheet).flatMap((c) => {
    if (saysSheet(model, c, sheet)) return [];
    const there = kin.map((s) => s.cells.get(c.at.row, c.at.col));
    const from = kin.find((s, k) => saysSheet(model, c, s) && there[k] !== undefined);
    if (from === undefined || !kin.every((s, k) => saysSheet(model, there[k], s))) return [];
    return [{ from, at: a1(c), text: textOf(c) }];
  });
  const charts = sheet.charts.flatMap((c, k) => {
    const from = kin.find((s) => names(c.title ?? "", s));
    return from === undefined || names(c.title ?? "", sheet) || !kin.every((s) => names(s.charts[k]?.title ?? "", s)) ? [] : [{ from, at: `the title of chart ${c.n}`, text: c.title }];
  });
  return [...Map.groupBy([...cells, ...charts], (x) => x.from).entries()].map(([from, all]) => {
    const text = all[0]?.text ?? null;
    return {
      key: `names another sheet ${sheet.name}`,
      at: `sheet "${sheet.name}", ${listed(all.map((x) => x.at))}`,
      seen: `still ${all.length === 1 ? "names" : "name"} ${from.name}${text === null ? "" : `, "${text.length > QUOTED ? `${text.slice(0, QUOTED - 1).trimEnd()}…` : text}"`}, where the other sheets of its kind name themselves`,
      fix: `Have ${all.length === 1 ? "it" : "them"} name ${sheet.name}`,
      rank: 1,
    };
  });
}

/** Rows at a sheet's head where its title stands. */
const HEAD = 3;
/** A name with any month for any other, and any figure. */
const shapeOf = (name: string): string => wordsOf(name).map((w) => (monthsIn(w).length > 0 ? "M" : w.replace(/\d+/gu, "0"))).join(" ");

/** The same where one sheet of the kind stood there alone: the title of "Q3 loads" is that of "Q2 loads", word for word, and says Q2. */
function keepsTitle({ sheet, kin }: Next): Finding[] {
  const [from, more] = kin;
  if (from === undefined || more !== undefined || shapeOf(from.name) !== shapeOf(sheet.name)) return [];
  const [then, now] = [wordsOf(from.name), wordsOf(sheet.name)];
  const [old, own] = [then.filter((w) => !now.includes(w)), now.filter((w) => !then.includes(w))];
  const title = cellsIn(sheet).find((c) => {
    const text = textOf(c);
    if (c.at.row > HEAD || text === null || text !== textOf(from.cells.get(c.at.row, c.at.col))) return false;
    const [words, months] = [wordsOf(text), monthsIn(text)];
    const says = (w: string): boolean => words.includes(w) || monthsIn(w).some((m) => months.includes(m));
    // One of a row of headings by number or by month, "Grade 1" to "Grade 5", is no title.
    const isOneOf = sheet.cells.row(c.at.row).some((x) => x !== c && shapeOf(textOf(x) ?? "") === shapeOf(text));
    return old.length > 0 && old.every(says) && !own.some(says) && !isOneOf;
  });
  return title === undefined ? [] : [{
    key: `names another sheet ${sheet.name}`,
    at: `sheet "${sheet.name}", ${a1(title)}`,
    seen: `its title is still that of ${from.name}, "${textOf(title) ?? ""}"`,
    fix: `Have it say ${sheet.name}`,
    rank: 1,
  }];
}

/** The one other sheet a formula reads; null where it reads none, or several. */
function readsFrom(model: WorkbookModel, cell: CellModel | undefined, on: SheetModel): SheetModel | null {
  const keys = new Set((cell?.formula?.refs ?? []).flatMap((r) => ((r.kind === "cell" || r.kind === "range") && r.sheet !== null && r.sheet !== on.key ? [r.sheet] : [])));
  const [key, more] = keys;
  return key === undefined || more !== undefined ? null : (model.sheets.find((s) => s.key === key) ?? null);
}

/** The formulas that read the sheet before their own on each of the others, and here the one before the last. */
function readsTooEarly(model: WorkbookModel, { sheet, kin }: Next): Finding[] {
  const last = kin.at(-1);
  if (last === undefined || kin.length < KIN + 1 || model.sheets.indexOf(sheet) < model.sheets.indexOf(last)) return [];
  const cells = cellsIn(sheet).filter((c) => {
    const from = readsFrom(model, c, sheet);
    return from !== null && from === kin.at(-2) && kin.slice(1).every((s, k) => readsFrom(model, s.cells.get(c.at.row, c.at.col), s) === kin[k]);
  });
  const [first] = cells;
  if (first === undefined) return [];
  const one = cells.length === 1;
  return [{
    key: `reads the sheet before the last ${sheet.name}`,
    at: cellsOn(sheet.name, cells.map((c) => c.at)),
    seen: `${one ? "reads" : "read"} ${kin.at(-2)?.name ?? ""}, as on ${last.name}, and on each of the other sheets ${one ? "it reads" : "they read"} the one before`,
    fix: `Have ${one ? "it" : "them"} read ${last.name}, or say in your reply why ${one ? "it reads" : "they read"} ${kin.at(-2)?.name ?? ""}`,
    rank: 1,
  }];
}

/** The cells of one line of a sheet that each read one sheet of the kind, in the row or the column that names it. */
interface Told {
  readonly cell: CellModel;
  readonly reads: SheetModel;
  readonly named: SheetModel;
}

function namedIn(on: SheetModel, { at }: CellModel, across: boolean, sheets: readonly SheetModel[]): SheetModel | null {
  const line = across ? on.cells.rowNumbers().filter((r) => r < at.row).flatMap((r) => on.cells.get(r, at.col) ?? []) : on.cells.row(at.row).filter((c) => c.at.col < at.col);
  const heads = line.flatMap((c) => ((t) => (t === null ? [] : sheets.filter((s) => names(t, s))))(textOf(c)));
  return new Set(heads).size === 1 ? (heads[0] ?? null) : null;
}

/** The cells of a summary that read another sheet than the one their row, or their column, names, where all others do not. */
function readsAnother(model: WorkbookModel, on: SheetModel, sheets: readonly SheetModel[]): Told[] {
  const reading = cellsIn(on).flatMap((cell) => ((reads) => (reads !== null && sheets.includes(reads) ? [{ cell, reads }] : []))(readsFrom(model, cell, on)));
  return [false, true].flatMap((across) =>
    [...Map.groupBy(reading, ({ cell }) => (across ? cell.at.row : cell.at.col)).values()].flatMap((line) => {
      const told = line.flatMap((x) => ((named) => (named === null ? [] : [{ ...x, named }]))(namedIn(on, x.cell, across, sheets)));
      const off = told.filter((x) => x.reads !== x.named);
      return told.length === line.length && off.length > 0 && told.length - off.length > KIN * off.length - 1 && new Set(told.map((x) => x.named)).size === told.length ? off : [];
    }),
  );
}

/** The sheets that the formulas of one read, a span of them by each sheet in it. */
function readBy(model: WorkbookModel, on: SheetModel): (s: SheetModel) => boolean {
  const refs = cellsIn(on).flatMap((c) => c.formula?.refs ?? []);
  const spans = refs.flatMap((r) => (r.kind === "three_d" ? [r.sheets.map((k) => model.sheets.findIndex((s) => s.key === k))] : []));
  const read = new Set(refs.flatMap((r) => (r.kind !== "three_d" && "sheet" in r && r.sheet !== null ? [r.sheet] : [])));
  return (s) => read.has(s.key) || spans.some(([a = -1, b = -1]) => ((k) => k >= Math.min(a, b) && k <= Math.max(a, b))(model.sheets.indexOf(s)));
}

/**
 * Whether a summary would count twice, or count nothing, with it: a quarter that sums its months, a form of another name
 * with no figure in it, a plan for one of the months.
 */
function isApart(model: WorkbookModel, { sheet, kin }: Next): boolean {
  if (kin.filter(readBy(model, sheet)).length >= KIN) return true;
  const isFigure = (c: CellModel): boolean => c.formula === null && c.input.kind === "number" && formatKind(codeOf(model, c)) !== "date";
  if (!kin.some((s) => shapeOf(s.name) === shapeOf(sheet.name)) && !cellsIn(sheet).some(isFigure)) return true;
  return kin.some((s) => (/\d/u.test(s.name) || monthsIn(s.name).length > 0) && names(sheet.name, s));
}

function summaries(look: BookLook, kept: ReadonlyMap<SheetModel, SheetModel>, next: readonly Next[]): Finding[] {
  const { model } = look.now;
  const kin = [...new Set(next.flatMap((n) => n.kin))];
  const sheets = [...kin, ...next.map((n) => n.sheet)];
  return model.sheets.filter((s) => s.kind === "worksheet" && !sheets.includes(s) && kept.has(s)).flatMap((on): Finding[] => {
    const isRead = readBy(model, on);
    const astray = readsAnother(model, on, sheets);
    const out = next.filter((n) => n.kin.every(isRead) && !isRead(n.sheet) && !astray.some((x) => x.named === n.sheet) && !isApart(model, n)).map((n) => n.sheet.name);
    const missed: Finding[] = out.length === 0 ? [] : [{
      key: `summary without ${on.name} ${out.join("|")}`,
      at: `sheet "${on.name}"`,
      seen: `it reads ${listed(kin.length > 3 ? [`"${kin[0]?.name ?? ""}"`, `the ${kin.length - 1} others of its kind`] : kin.map((s) => `"${s.name}"`))}, and nothing of the new ${out.length === 1 ? "sheet" : "sheets"} ${listed(out.map((n) => `"${n}"`))}`,
      fix: `Take ${out.length === 1 ? "it" : "them"} in there too, or say in your reply that ${out.length === 1 ? "it is" : "they are"} not counted there`,
      rank: 1,
    }];
    const off = astray.map(({ cell, reads, named }): Finding => ({
      key: `reads another sheet ${on.name} ${a1(cell)}`,
      at: `sheet "${on.name}", ${a1(cell)}`,
      seen: `it reads ${reads.name} beside the name ${named.name}, and each of the others reads the sheet it is named for`,
      fix: `Have it read ${named.name}`,
      rank: 1,
    }));
    return [...missed, ...off];
  });
}

export function nextSheetFindings(look: BookLook): Finding[] {
  const { was, now } = look;
  if (was === null) return [];
  const kept = new Map([...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  const next = nextSheets(now.model, new Set(kept.keys()));
  if (next.length === 0) return [];
  return [...next.flatMap((n) => [...namesAnother(now.model, n), ...readsTooEarly(now.model, n)]), ...summaries(look, kept, next.filter((n) => n.kin.length >= KIN))];
}
