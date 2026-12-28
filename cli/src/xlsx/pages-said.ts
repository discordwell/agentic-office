// How the sheets a workbook save wrote print, for its receipt: more pages or fewer, a scale too small to read, and the
// one fix that makes a sheet that prints more than one page across read on paper.
import { FAINT, printPagesText, type PrintPages } from "@agentic-office/contracts";
import {
  headerRows,
  NARROW_DIGIT_PX,
  pastFirstPage,
  printEstimate,
  printPagesOf,
  repeatedRows,
  splitOf,
  splitText,
  wrapText,
  type PrintEstimate,
} from "@agentic-office/service/core/printing";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { asDigit, bookLine, chartsWhole, chartWords, drawnSince, listAlone, nowNamed, otherHeading, pagesEmpty, chartsPlaced, printsSmall, repeatWords, smallPrint, withoutCause, withoutSaid } from "@agentic-office/service/ao/xlsx";
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { ReceiptInput } from "./receipt.ts";

/** How many columns tell a sheet's rows apart in print: those frozen at its left, else its first. */
const keyCount = (s: SheetModel): number => Math.max(1, s.frozen?.cols ?? 0);

/** Those columns in book.md's words. */
const keyColumns = (s: SheetModel): string =>
  keyCount(s) === 1 ? "column A" : `columns A to ${columnLetters(keyCount(s))}`;

/** A default: below this one page wide is small type, so its key columns repeated are the fix. */
const READABLE = 70;

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/**
 * Text that sets the printed width, with what the sheet prints once that text keeps within the other columns: cut
 * into lines down its column where those columns are wider than its own and its lines' rows are empty, else wrapped
 * in its column.
 */
function runsText(
  after: WorkbookModel,
  s: SheetModel,
  spill: NonNullable<PrintEstimate["spill"]>,
  wrapped: number,
): string {
  const { row, col } = spill.at;
  const at = formatA1({ top: row, left: col, bottom: row, right: col }, null);
  const pages = wrapped === 1 ? "one page" : `${wrapped} pages`;
  const split = splitOf(after, s, spill);
  const keep = split === null ? wrapText(spill) : splitText(spill, split);
  return `${at}'s text runs to column ${columnLetters(spill.to)} and sets that width: ${keep}, so the sheet prints ${pages} across`;
}

/** ", each chart whole with `at A38:E56` on chart 1's line in charts.md", for charts the set-up of `to` would cut; "" for none. */
function chartsKept(s: SheetModel, to: SheetModel): string {
  const words = chartWords(s, to);
  return words === "" ? "" : `, each chart whole with ${words}`;
}

/** One page wide with the charts that widen it moved where they do not, where it then reads; null where it does not. */
function oneWideMoved(after: WorkbookModel, s: SheetModel, began: WorkbookModel | null): string | null {
  for (const landscape of s.print.landscape ? [true] : [false, true]) {
    const { sheet: to, words } = chartsPlaced(after, { ...s, print: { ...s.print, fitWidth: true, landscape } }, drawnSince(began, s));
    const { scale } = printEstimate(after, to);
    if (words.length > 0 && scale >= READABLE)
      return `${listed([...bookLine(s, to), ...words])} print it one page across at about ${scale}%`;
  }
  return null;
}

/**
 * The one fix that makes a sheet read on paper, where it prints more than one page across with no column repeated at
 * the left of the pages after the first, by what lies past its first page: to set without asking on a sheet the save
 * `made`; on a sheet the file had, whose set-up is the person's, the form to write if the person wants it. Rows of cells: one
 * page wide at the scale that comes to, turned when that scale is faint; where that scale is small type, its key
 * columns repeated on each page, after its list alone where that reads without what stands beside it, said to cut a text that runs past them, as a title in A1 does. Only charts: a
 * repeated column does not help them, so one page wide, or a move onto the first page where that is faint. Where text
 * that runs past the last value sets the width, wrapping it comes first and the fix is for the sheet so wrapped. null
 * where it prints one page across, repeats columns, or nothing that shows lies past. Where a program that
 * sets its columns narrower prints it one page across, the line says so.
 */
function readableLine({ after, began }: Pick<ReceiptInput, "after" | "began">, s: SheetModel, now: PrintPages, made: boolean): string | null {
  if (now.wide === 1 || now.left !== undefined) return null;
  const e = printEstimate(after, s);
  const runs = e.spill === null ? null : runsText(after, s, e.spill, e.bare.wide);
  const fitted = (landscape: boolean): SheetModel => ({ ...s, print: { ...s.print, fitWidth: true, landscape } });
  const fit = (sheet: SheetModel): number => {
    const f = printEstimate(after, sheet);
    return runs === null ? f.scale : f.bare.scale;
  };
  const one = fit(fitted(s.print.landscape));
  const turned = !s.print.landscape && one < FAINT ? fit(fitted(true)) : null;
  const wide = turned === null ? "` · one page wide`" : "` · one page wide · landscape`";
  const scale = turned ?? one;
  const whole = chartsKept(s, chartsWhole(after, fitted(s.print.landscape || turned !== null), false));
  const oneWide = `${wide} on its line in book.md prints it one page across at about ${scale}%${whole}`;
  const set = (fix: string): string =>
    `${made ? "set it without asking:" : "if the person wants it on paper,"} ${runs === null ? fix : `${runs}; after that, ${fix}`}`;
  const past = pastFirstPage(after, s, keyCount(s));
  const charts = past.charts.map((n) => `chart ${n}`);
  if (!past.cells) {
    if (charts.length === 0)
      return runs === null ? null : `${s.name} prints ${now.wide} pages across because ${runs}`;
    const first = (now.columns[0] ?? "").split(":");
    const shows = first.length === 1 ? `column ${first[0]}` : `columns ${first.join(" to ")}`;
    const [run, them] = charts.length === 1 ? ["runs", "it"] : ["run", "them"];
    const move = `a new \`at\` on its line in charts.md, within those columns, moves ${them} onto the first page`;
    return `${s.name} prints ${now.wide} pages across because ${listed(charts)} ${run} past the first page, which shows ${shows}; a repeated column does not help a chart, so ${set(scale >= FAINT ? oneWide : move)}`;
  }
  const key = keyColumns(s);
  const cut = past.cut[0];
  const cuts =
    cut === undefined
      ? ""
      : `, though it cuts ${formatA1({ top: cut.row, left: cut.col, bottom: cut.row, right: cut.col }, null)}'s text, which runs past ${key}, at ${key === "column A" ? "its" : "their"} edge on the pages after the first`;
  const repeat = `\` · prints ${key} at the left of each page\` repeats ${key} on each page${cuts}`;
  const moved = scale < READABLE ? oneWideMoved(after, s, began?.() ?? null) : null;
  const split = { ...s, print: { ...s.print, titleCols: { first: 1, last: keyCount(s) } } };
  const list = scale >= READABLE || runs !== null ? null : listAlone(after, s);
  const alone = list === null ? "" : `${bookLine(s, list.sheet).join("")} prints it one page across at about ${list.scale}%${withoutSaid(list)}; or, to print all of it, `;
  const fix = scale >= READABLE ? oneWide : `${alone}${moved ?? `${repeat}${chartsKept(s, chartsWhole(after, split))}`}`;
  const also = charts.length === 0 ? "" : `, with ${listed(charts)}`;
  const narrower = printEstimate(after, asDigit(s, NARROW_DIGIT_PX)).across.length;
  const where = narrower === 1 ? " in Excel on a Mac, on one in Excel on Windows" : "";
  return `${s.name} prints its rows across ${now.wide} pages${where}${also}, and only the first shows ${key}; ${set(fix)}`;
}

/**
 * That a sheet the file had shows the header it freezes on the first of its pages alone, with the words that repeat it,
 * offered, as its set-up is the person's. null where it prints one page down, repeats rows, or freezes none, and where
 * the later pages show another table, over which that header would stand.
 */
function headerOnce(after: WorkbookModel, s: SheetModel, now: PrintPages): string | null {
  if (now.tall < 2 || s.print.titleRows !== null || s.frozen === null || s.frozen.rows === 0) return null;
  const rows = headerRows(after, s);
  if (rows === null || repeatedRows(after, s)?.first !== rows.first) return null;
  const which = rows.first === rows.last ? `row ${rows.first}` : `rows ${rows.first} to ${rows.last}`;
  return `${s.name} shows its header, ${which}, on the first of its ${now.tall} pages alone; if the person wants it on each, \` · ${repeatWords(rows.first, rows.last)}\` on its line in book.md does that`;
}

/** The rows of a table that print under another one's heading, where the save set the sheet's printing or made it so. */
function misheadedNow(x: Pick<ReceiptInput, "before" | "after">, s: SheetModel, b: SheetModel | undefined, set: boolean): string[] {
  const line = otherHeading(x.after, s);
  return line === null || (!set && b !== undefined && otherHeading(x.before, b) !== null) ? [] : [line];
}

/** Points of scale a sheet loses in one save before that is said, once it prints under FAINT. */
const SHRUNK = 5;

/**
 * Each sheet the save wrote that now prints on more or fewer pages, across or down, or a page of nothing, or in type
 * too small to read that it did not print in before, where no print set-up said so: else only ao look shows it, often
 * after the folder is closed. A sheet the save wrote that prints
 * more than one page across with nothing to tell its rows apart on the later pages is named with how to print it
 * readably, to set where the save made the sheet, offered where the file had it (by its key, a rename kept). A sheet
 * one page wide in print too small to read has a ⚑ line of its own where the save made it, set its printing or made
 * it print smaller.
 */
export function pagesChanged(
  x: Pick<ReceiptInput, "before" | "after" | "sent" | "began">,
  said: readonly string[],
): string[] {
  const named = nowNamed(x.before, x.after);
  const wrote = new Set(
    x.sent.applied.flatMap((a) => a.edits.map((e) => ("sheet" in e ? named(e.sheet) : ""))),
  );
  return x.after.sheets.flatMap((s) => {
    if (s.kind !== "worksheet" || !wrote.has(s.name)) return [];
    const b = x.before.sheets.find((y) => y.key === s.key);
    const now = printPagesOf(x.after, s);
    const readable = readableLine(x, s, now, b === undefined);
    const was = b === undefined ? null : printPagesOf(x.before, b);
    const told = said.some((l) => l.startsWith(`${s.name} `));
    // An empty sheet, or one not one page wide, had no small print to compare with.
    const before = b?.print.fitWidth === true && b.used !== null ? (was?.scale ?? null) : null;
    const small = told || was === null || now.scale < was.scale ? printsSmall(x.after, s) : null;
    const flag = small === null ? [] : [smallPrint(x.after, s, before, s.charts.length === 0 ? null : (x.began?.() ?? null))];
    if (was === null) return [...misheadedNow(x, s, b, told), ...flag, ...(readable === null ? [] : [readable])];
    const paged = now.wide !== was.wide || now.tall !== was.tall;
    // The flag names the scale before, but a text to cut into lines is said in the sheet's own line.
    const shrunk =
      small !== "flag" && now.scale < FAINT && (small === "split" || was.scale - now.scale >= SHRUNK);
    const changed = paged || shrunk || (now.blank !== undefined && was.blank === undefined);
    const then = shrunk
      ? `${was.wide} wide and ${was.tall} tall at about ${was.scale}%`
      : `${was.wide} wide and ${was.tall} tall`;
    const asks = told || now.tall !== was.tall || b?.frozen === null;
    const once = asks ? headerOnce(x.after, s, now) : null;
    return [
      ...(told || !changed
        ? []
        : [
            `${s.name} ${printPagesText(small === "flag" ? withoutCause(now) : now)}${pagesEmpty(x.after, s, now)}; before this save, ${then}`,
          ]),
      ...(once === null ? [] : [once]),
      ...misheadedNow(x, s, b, told),
      ...flag,
      ...(readable === null ? [] : [readable]),
    ];
  });
}
