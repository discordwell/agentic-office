// Days a change wrote into a column of dates in the form its program gives a day by itself, "2027-03-23 0:00:00" under
// "09/03/2027", or in a column of its own, each day with a midnight behind it. Such a day is often too wide for its column
// as well and shows ###: a wider column then leaves the form.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { columnWidth, shownText, textNeed, widthFor } from "@agentic-office/service/core/regions";
import { formatKind, showsHours, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { StillFault } from "../still-faults.ts";
import { blocksOf, codeOf, oldOf } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** The other days of a column that show its form. */
const OTHERS = 3;
/** The form openpyxl and pandas give a day that a script hands them. */
const isProgram = (code: string): boolean => /^yyyy-mm-dd(?: h{1,2}:mm:ss)?$/u.test(code.replaceAll("\\", "").toLowerCase());
const DAY = "yyyy-mm-dd";

interface Odd {
  readonly cells: readonly CellModel[];
  /** The others' format; null where all of the column stand so. */
  readonly code: string | null;
  /** What the first shows, and would show in it. */
  readonly shows: string;
  readonly would: string;
}

function oddIn(model: WorkbookModel, days: readonly CellModel[], isNew: (c: CellModel) => boolean): Odd[] {
  const [odd, others] = [days.filter((c) => isProgram(codeOf(model, c))), days.filter((c) => !isProgram(codeOf(model, c)))];
  const [code, ...more] = new Set(others.map((c) => codeOf(model, c)));
  const [other] = others;
  const cells = odd.filter(isNew);
  const [one] = cells;
  if (one !== undefined && others.length === 0 && cells.length === days.length && cells.every((c) => showsHours(codeOf(model, c)) && c.input.kind === "number" && Number.isInteger(c.input.n)))
    return [{ cells, code: null, shows: shownText(one, model).shown, would: shownText(one, model).shown.split(" ")[0] ?? "" }];
  if (one === undefined || other === undefined || code === undefined || more.length > 0 || others.length < Math.max(OTHERS, odd.length)) return [];
  // A time of its own is told by the longer form.
  if (cells.some((c) => c.input.kind !== "number" || !Number.isInteger(c.input.n))) return [];
  const [shows, would] = [one, { ...one, xf: other.xf }].map((c) => shownText(c, model).shown);
  return shows === undefined || would === undefined || shows === would ? [] : [{ cells, code, shows, would }];
}

function oddOn({ was, now }: BookLook): { readonly sheet: SheetModel; readonly odd: readonly Odd[] }[] {
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet) => {
    const days = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter((c) => c.input.kind === "number" && formatKind(codeOf(now.model, c)) === "date"));
    if (!days.some((c) => isProgram(codeOf(now.model, c)))) return [];
    const old = olds.get(sheet);
    const twin = old === undefined ? null : oldOf(old, sheet);
    const isNew = (c: CellModel): boolean => {
      const stood = twin?.(c);
      // A text that a change made a day of is named by itself (book-number-form.ts).
      return stood === undefined || was === null || (stood.input.kind !== "text" && !isProgram(codeOf(was.model, stood)));
    };
    const block = blocksOf(sheet);
    const odd = [...Map.groupBy(days, (c) => `${c.at.col} ${block(c.at.row)[0]}`).values()].flatMap((all) => oddIn(now.model, all, isNew));
    return odd.length === 0 ? [] : [{ sheet, odd }];
  });
}

/** The line on columns of days that all show a midnight, with a width where a column is too narrow for the day alone. */
function midnights(model: WorkbookModel, sheet: SheetModel, odd: readonly Odd[]): Finding[] {
  const cells = odd.flatMap((o) => o.cells);
  const [first] = odd;
  if (first === undefined) return [];
  const many = cells.length > 1;
  const widths = odd.flatMap(({ cells: [c], would }) => {
    const need = c === undefined ? 0 : textNeed(model, c.xf, would).need;
    return c === undefined || need <= columnWidth(sheet, c.at.col) ? [] : [`column ${columnLetters(c.at.col)} a width of ${widthFor(need)}`];
  });
  return [{
    key: `midnights ${sheet.name}`,
    at: cellsOn(sheet.name, cells.map((c) => c.at)),
    seen: `${many ? "days that each show the midnight" : "a day that shows the midnight"} a program puts behind it, "${first.shows}"`,
    fix: `Give ${many ? "them" : "it"} a day's number format, \`${DAY}\` or the one of the workbook's other dates${widths.length === 0 ? "" : `, and ${listed(widths)}`}`,
    rank: 1,
  }];
}

export const oddDates = (look: BookLook): Finding[] =>
  oddOn(look).flatMap(({ sheet, odd: all }): Finding[] => {
    const odd = all.flatMap((o) => (o.code === null ? [] : [{ ...o, code: o.code }]));
    return [...midnights(look.now.model, sheet, all.filter((o) => o.code === null)), ...inOtherForm(sheet, odd)];
  });

function inOtherForm(sheet: SheetModel, odd: readonly (Odd & { readonly code: string })[]): Finding[] {
  const [one] = odd;
  const first = one?.cells[0];
  if (one === undefined || first === undefined) return [];
  const cells = odd.flatMap((o) => o.cells);
  const many = cells.length > 1;
  const codes = new Map(odd.map((o) => [o.code, columnLetters(o.cells[0]?.at.col ?? 1)] as const));
  return [{
    key: `dateform ${sheet.name}`,
    at: cellsOn(sheet.name, cells.map((c) => c.at)),
    seen: `${many ? "dates in another form than the others of their column" : "a date in another form than the others of its column"}: "${one.shows}"${many ? ` in ${formatA1({ top: first.at.row, bottom: first.at.row, left: first.at.col, right: first.at.col }, null)}` : ""}, which would be "${one.would}" in theirs`,
    fix: `Give ${many ? "them their" : "it its"} column's number format, ${listed([...codes].map(([code, col]) => `\`${code}\`${codes.size > 1 ? ` in ${col}` : ""}`))}`,
    rank: 1,
  }];
}

/** Whether a fault says only that such days show ###, which their column's form mends where the others show in it. */
export function ofOddDates(look: BookLook): (f: StillFault) => boolean {
  const odd = new Map(oddOn(look).map(({ sheet, odd: all }) => [String(sheet.key), new Set(all.flatMap((o) => o.cells.map((c) => `${columnLetters(c.at.col)}${c.at.row}`)))] as const));
  return ({ watch }) => watch?.kind === "hashes" && watch.cells.length > 0 && watch.cells.every((c) => odd.get(watch.sheet)?.has(c) === true);
}
