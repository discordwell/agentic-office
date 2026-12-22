// Numbers, days and times that stand in their column as text, as a script writes what it read from a file of words: the
// sheet looks right, a sum leaves them out, and a sort puts them after every figure.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { figureIn, type Figure } from "@agentic-office/service/ao/xlsx";
import { isFilled } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { block, codeOf, numeric, plain } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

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

/** The typed texts of a sheet that read as a figure, by their column. A cell whose format is Text holds one on purpose. */
function textsOf(model: WorkbookModel, sheet: SheetModel): Map<number, Text[]> {
  const all = sheet.cells.rowNumbers().flatMap((r) =>
    sheet.cells.row(r).flatMap((cell): Text[] => {
      const words = cell.formula === null && cell.input.kind === "text" ? cell.input.s : null;
      const is = words === null || !/\d/u.test(words) || formatKind(codeOf(model, cell)) === "text" ? null : figureIn(words);
      return is === null || words === null ? [] : [{ cell, words, is }];
    }),
  );
  return Map.groupBy(all, (t) => t.cell.at.col);
}

/** The figures of the texts' own kind in their column, between the blank rows around the first of them. */
function besides(model: WorkbookModel, sheet: SheetModel, [text]: readonly Text[]): CellModel[] {
  if (text === undefined) return [];
  const [first, last] = block(sheet, text.cell.at.row);
  return Array.from({ length: last - first + 1 }, (_, k) => sheet.cells.get(first + k, text.cell.at.col)).flatMap((c) =>
    c !== undefined && numeric(model, c) && kindOf(model, c) === text.is ? [c] : [],
  );
}

/** Whether nothing stands over it in its block: a year over its column is a heading. */
function heads(sheet: SheetModel, { cell }: Text): boolean {
  const [first] = block(sheet, cell.at.row);
  for (let row = first; row < cell.at.row; row++) if (isFilled(sheet.cells.get(row, cell.at.col))) return false;
  return true;
}

/** The cell of the old sheet that each cell of the new one was. */
function oldOf(old: SheetModel, sheet: SheetModel): (c: CellModel) => CellModel | undefined {
  const rows = rowsNow(old, sheet);
  const [byRow, byCol] = [rows.now, colsNow(old, sheet, rows).now].map((m) => new Map([...m].map(([from, to]) => [to, from] as const)));
  return (c) => {
    const row = byRow?.get(c.at.row);
    return row === undefined ? undefined : old.cells.get(row, byCol?.get(c.at.col) ?? c.at.col);
  };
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

/** The figures of a workbook that stand as text among figures, or were figures in the old file. */
export function textFigures({ was, now }: BookLook): Finding[] {
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet) => {
    const texts = textsOf(now.model, sheet);
    if (texts.size === 0) return [];
    const old = olds.get(sheet);
    const twin = old === undefined || was === null ? null : oldOf(old, sheet);
    const found = [...texts.values()].flatMap((col) =>
      [...Map.groupBy(col, (t) => `${t.is} ${block(sheet, t.cell.at.row).join(":")}`).values()].flatMap((all): Named[] => {
        const beside = besides(now.model, sheet, all);
        const [other] = beside;
        const form = other === undefined || beside.some((c) => codeOf(now.model, c) !== codeOf(now.model, other)) ? null : codeOf(now.model, other);
        const code = (t: Text): string | null => (form !== null && !plain(form) && plain(codeOf(now.model, t.cell)) ? form : null);
        const stood = (t: Text): boolean => twin?.(t.cell)?.input.kind === "text";
        const wasOne = (t: Text): boolean => {
          const c = twin?.(t.cell);
          return c !== undefined && was !== null && c.input.kind === "number" && kindOf(was.model, c) === t.is;
        };
        const among = all.filter((t) => !heads(sheet, t));
        const enough = twin === null ? beside.length >= Math.max(ALONE, among.length) : beside.length >= BESIDE && !all.some(stood);
        return all.filter((t) => wasOne(t) || (enough && among.includes(t))).map((t) => ({ ...t, was: wasOne(t), code: code(t) }));
      }),
    );
    return [...Map.groupBy(found, (t) => t.is)].flatMap(([is, all]) => finding(sheet, is, all));
  });
}
