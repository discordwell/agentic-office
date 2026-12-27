// Numbers, days and times that stand in their column as text, as a script writes what it read from a file of words: the
// sheet looks right, a sum leaves them out, and a sort puts them after every figure.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { figureIn, type Figure } from "@agentic-office/service/ao/xlsx";
import { isFilled } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { blocksOf, codeOf, numeric, oldOf, plain, type Block } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import { once, type BookLook } from "./parts.ts";

/** Figures beside them that show what their column holds; of a file with no old one, more, and as many as the texts. */
const BESIDE = 3;
const ALONE = 4;
/** Places named: which cells are texts is seen nowhere on the sheet. */
const PLACES = 12;

interface Text {
  readonly cell: CellModel;
  readonly words: string;
  readonly is: Figure;
}

const kindOf = (model: WorkbookModel, c: CellModel): Figure => {
  const kind = formatKind(codeOf(model, c));
  return kind === "date" || kind === "time" ? kind : "number";
};

/** The label of a version, "2.0", which as a number shows "2". */
const VERSION = /^\s*(?:version|release|edition|revision|rev|build)\P{L}*$/iu;
/** Of a number that counts nothing, "Our order no.": not "Number of boats", nor "Shed no. 4", which a list has beside its amounts. */
const NAMED = /^(?!.*(?:\d|\b(?:nos?|nr|number)\.? of\b)).*\b(?:nos?(?=\.|:|\s*$)|nr|number|id|code|ref|reference|zip|postcode)\b/iu;
/** Beside these a short number may be what they cost. */
const LINE = /\b(?:account|phone|tel|mobile)\b/iu;
const LONG = 6;
/** Whether a text is by its row's label a version, or a number to order, to call or to pay by. */
const isName = (row: readonly CellModel[], cell: CellModel, words: string): boolean => {
  const label = row.findLast((c) => c.at.col < cell.at.col && isFilled(c))?.input;
  if (label?.kind !== "text") return false;
  const digits = /^\s*\d[\d ]*$/u.test(words) ? words.replace(/ /gu, "").length : 0;
  return VERSION.test(label.s) || (digits > 0 && NAMED.test(label.s)) || (digits >= LONG && LINE.test(label.s));
};

/** The typed texts of a sheet that read as a figure, by their column. A cell whose format is Text holds one on purpose. */
function textsOf(model: WorkbookModel, sheet: SheetModel): Map<number, Text[]> {
  const all = sheet.cells.rowNumbers().flatMap((r) =>
    sheet.cells.row(r).flatMap((cell): Text[] => {
      const words = cell.formula === null && cell.input.kind === "text" ? cell.input.s : null;
      const is = words === null || !/\d/u.test(words) || formatKind(codeOf(model, cell)) === "text" || isName(sheet.cells.row(r), cell, words) ? null : figureIn(words);
      return is === null || words === null ? [] : [{ cell, words, is }];
    }),
  );
  return Map.groupBy(all, (t) => t.cell.at.col);
}

/** The figures of the texts' own kind in their column, between the blank rows around them. */
function besides(model: WorkbookModel, sheet: SheetModel, [text]: readonly Text[], [first, last]: Block): CellModel[] {
  if (text === undefined) return [];
  return Array.from({ length: last - first + 1 }, (_, k) => sheet.cells.get(first + k, text.cell.at.col)).flatMap((c) =>
    c !== undefined && numeric(model, c) && kindOf(model, c) === text.is ? [c] : [],
  );
}

/** Texts that make a column of figures where no figure stands beside them. */
const WHOLE = 3;
/** Cells over them at the most: a heading and a title. */
const HEADS = 2;
/** "18.30" and "10.05", as many write the hour. */
const HOUR = /^(?:[01]?\d|2[0-3])\.[0-5][05]$/u;
/** A figure's own signs: money, a share, a mark between thousands, two decimals. */
const AMOUNT = /\p{Sc}|%$|\d[,.\u00a0\u202f ]\d{3}(?!\d)|[.,]\d{2}(?!\d)/u;
/** Headings over bare digits that are figures, and headings over ones that are names. */
const COUNTS = /\b(?:qty|quantity|count|units|stock|hours|days|price|cost(?! cent(?:re|er))|costs|amount|total|value|budget|spent|revenue|sales|score|weight|height|length|width|area|age|bales|pieces|boxes|antall|beløp|pris|sum|menge|anzahl|preis|betrag|kosten|montant|prix|quantité|cantidad|precio|importe)\b/iu;
const NAMES = /\b(?:no|nr|nos|number|id|ids|code|codes|ref|reference|sku|shelf|clause|section|item|version|release|released|year|phone|tel|mobile|zip|postcode|account)\b|[#§№]/iu;

/** Whether the texts of one column are all that it holds under its heading, and figures and no names: clauses, 1.1, 1.2, and versions count on. */
function isWhole(sheet: SheetModel, texts: readonly Text[], [first, last]: Block): boolean {
  const [one] = texts;
  if (one === undefined || texts.length < WHOLE) return false;
  const cells = Array.from({ length: last - first + 1 }, (_, k) => sheet.cells.get(first + k, one.cell.at.col)).flatMap((c) => (isFilled(c) && c !== undefined ? [c] : []));
  const head = cells.slice(0, cells.length - texts.length);
  const words = head.map((c) => (c.input.kind === "text" ? c.input.s : "")).join(" ");
  if (head.length === 0 || head.length > HEADS || cells.at(-1) !== texts.at(-1)?.cell || cells[head.length] !== one.cell || NAMES.test(words)) return false;
  if (!COUNTS.test(words) && texts.every((t) => HOUR.test(t.words.trim()))) return false;
  const values = texts.map((t) => Number(t.words));
  const countsOn = values.every((v, k) => k === 0 || v > (values[k - 1] ?? 0));
  return texts.some((t) => AMOUNT.test(t.words.trim())) || COUNTS.test(words) || (texts.every((t) => /^-?\d+[.,]\d+$/u.test(t.words.trim())) && !countsOn);
}

/** Whether nothing stands over it in its block: a year over its column is a heading. */
function heads(sheet: SheetModel, { cell }: Text, [first]: Block): boolean {
  for (let row = first; row < cell.at.row; row++) if (isFilled(sheet.cells.get(row, cell.at.col))) return false;
  return true;
}

/** Numbers of lines or of versions, 1.2 and 1.10, and two of them that no figure can hold: one of three parts, and a tenth. */
const COUNTED = /^\d{1,3}(?:\.\d{1,3})+$/u;
const PARTS = /^\d{1,3}(?:\.\d{1,3}){2,}$/u;
const TENTH = /^(\d{1,3})\.10$/u;
/** Whether the texts of a column count its lines or its versions, so that they are texts by right. */
function countsLines(sheet: SheetModel, texts: readonly Text[], [first]: Block): boolean {
  const [one] = texts;
  if (one === undefined || !texts.every((t) => COUNTED.test(t.words.trim()))) return false;
  const held = sheet.cells.rowNumbers().flatMap((row) => {
    const input = sheet.cells.get(row, one.cell.at.col)?.input;
    return input?.kind === "text" ? [{ row, words: input.s.trim() }] : input?.kind === "number" ? [{ row, words: String(input.n) }] : [];
  });
  const all = new Set(held.map((h) => h.words));
  const head = held.find((h) => h.row >= first)?.words ?? "";
  return NAMES.test(head) || held.some(({ words }) => PARTS.test(words) || all.has(`${TENTH.exec(words)?.[1] ?? ""}.9`));
}

const SAID: Readonly<Record<Figure, readonly [one: string, many: string, does: string, as: string]>> = {
  number: ["a number", "numbers", "a sum leaves", "openpyxl: a number, not a string"],
  date: ["a date", "dates", "MIN, MAX and a count by date leave", "openpyxl: a datetime.date, not a string"],
  time: ["a time", "times", "a sum of hours leaves", "openpyxl: a datetime.time or a share of a day, not a string"],
};

/** Of days typed in digits, whether the day or the month comes first, where none of them tells. */
function eitherWay(all: readonly Text[]): string {
  const days = all.flatMap(({ words }) => {
    const [, a, b] = (/^\s*(\d{1,2})[./-](\d{1,2})[./-]/u.exec(words) ?? []).map(Number);
    return a === undefined || b === undefined ? [] : [{ words: words.trim(), a, b }];
  });
  const open = days.find(({ a, b }) => a !== b);
  return open === undefined || days.some(({ a, b }) => a > 12 || b > 12) ? "" : `. Whether ${open.words} has the day or the month first, its source says`;
}

/** What a number loses with its signs, where no format of the column brings them back. */
function signOf(words: string): string {
  if (words.endsWith("%")) return ", 15% as 0.15, with a number format that shows the %";
  const [sign] = /\p{Sc}/u.exec(words) ?? [];
  return sign === undefined ? "" : `, with a number format that shows the ${sign}`;
}

interface Named extends Text {
  /** Whether it was the figure itself before. */
  readonly was: boolean;
  /** The format of the others of its column, where it has none of its own. */
  readonly code: string | null;
}

function finding(sheet: SheetModel, is: Figure, all: readonly Named[]): Finding[] {
  const [first] = all;
  if (first === undefined) return [];
  const many = all.length > 1;
  const [one, more, does, as] = SAID[is];
  const them = many ? "them" : "it";
  const codes = new Set(all.map((t) => t.code));
  const [code] = codes;
  const again = all.every((t) => t.was);
  const words = first.words.trim();
  const form = codes.size === 1 && code != null ? `, in ${many ? "their" : "its"} column's format, \`${code}\`` : is === "number" ? signOf(words) : "";
  return [{
    key: `textfigure ${sheet.name} ${is}`,
    at: cellsOn(sheet.name, all.map((t) => t.cell.at), PLACES),
    seen: `${many ? `texts that read as ${more}` : `a text that reads as ${one}`}, "${words}": ${does} ${them} out, and a sort puts ${them} after every ${is}`,
    fix: `Write ${them} as ${many ? more : one}${again ? " again" : ""} (${as})${form}${is === "date" && !again ? eitherWay(all) : ""}`,
    rank: 1,
  }];
}

/** Functions that take the figures of a range and leave out its texts. */
const TAKES = new Set(["SUM", "SUBTOTAL", "AVERAGE", "MEDIAN", "MAX", "MIN"]);

/** Whether a cell stands in a range that a total takes, which leaves it out. */
function takenBy(model: WorkbookModel): (sheet: SheetModel, c: CellModel) => boolean {
  const ranges = model.sheets.flatMap((on) =>
    on.cells.rowNumbers().flatMap((r) => on.cells.row(r)).flatMap(({ formula: f }) => {
      if (f === null || f.functions.length === 0 || !f.functions.every((name) => TAKES.has(name))) return [];
      return f.refs.flatMap((ref) => (ref.kind === "range" ? [{ sheet: ref.sheet ?? on.key, ...ref.range }] : []));
    }),
  );
  return (sheet, { at }) => ranges.some((r) => r.sheet === sheet.key && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right);
}

/** "(12)", a loss where others of its column are below nought, and else a number that somebody put in brackets. */
const BRACKETED = /^\s*\(\d+\)\s*$/u;
const isBelow = ({ input }: CellModel): boolean => input.kind === "number" && input.n < 0;

interface On {
  readonly sheet: SheetModel;
  readonly texts: readonly Named[];
}
/** The figures of a workbook that stand as text among figures or in a total's range, all of a new column, or were figures in the old file. */
export function figuresAsTexts({ was, now }: BookLook): On[] {
  const taken = once(() => takenBy(now.model));
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet) => {
    const typed = textsOf(now.model, sheet);
    if (typed.size === 0) return [];
    const block = blocksOf(sheet);
    const old = olds.get(sheet);
    const twin = old === undefined || was === null ? null : oldOf(old, sheet);
    const found = [...typed.values()].flatMap((col) =>
      [...Map.groupBy(col, (t) => `${t.is} ${block(t.cell.at.row).join(":")}`).values()].flatMap((all): Named[] => {
        const rows = block(all[0]?.cell.at.row ?? 0);
        if (countsLines(sheet, all, rows)) return [];
        const beside = besides(now.model, sheet, all, rows);
        const [other] = beside;
        const form = other === undefined || beside.some((c) => codeOf(now.model, c) !== codeOf(now.model, other)) ? null : codeOf(now.model, other);
        const code = (t: Text): string | null => (form !== null && !plain(form) && plain(codeOf(now.model, t.cell)) ? form : null);
        const stood = (t: Text): boolean => twin?.(t.cell)?.input.kind === "text";
        const wasOne = (t: Text): boolean => {
          const c = twin?.(t.cell);
          return c !== undefined && was !== null && c.input.kind === "number" && kindOf(was.model, c) === t.is;
        };
        const among = all.filter((t) => !heads(sheet, t, rows) && (!BRACKETED.test(t.words) || beside.some(isBelow)));
        const enough = twin === null ? beside.length >= Math.max(ALONE, among.length) : beside.length >= BESIDE && !all.some(stood);
        const isColumn = beside.length === 0 && !all.some(stood) && isWhole(sheet, among, rows);
        const leftOut = (t: Text): boolean => t.is === "number" && among.includes(t) && !stood(t) && taken()(sheet, t.cell);
        return all.filter((t) => wasOne(t) || ((enough || (isColumn && t.is === "number")) && among.includes(t)) || leftOut(t)).map((t) => ({ ...t, was: wasOne(t), code: code(t) }));
      }),
    );
    return found.length === 0 ? [] : [{ sheet, texts: found }];
  });
}
export const textFigures = (look: BookLook): Finding[] =>
  figuresAsTexts(look).flatMap(({ sheet, texts }) => [...Map.groupBy(texts, (t) => t.is)].flatMap(([is, all]) => finding(sheet, is, all)));
