// A sheet's print estimate (estimate.ts) in the words a receipt and doc.check give it (contracts PrintPages).
import { FAINT, type PrintPages } from "@agentic-office/contracts";
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { printEstimate, type PrintEstimate } from "./estimate.ts";
import { columnPoints } from "./measure.ts";
import { splitOf, splitText } from "./split.ts";
import { wrapOf, wrapText } from "./wrap.ts";

const span = (first: number, last: number): string =>
  first === last ? columnLetters(first) : `${columnLetters(first)}:${columnLetters(last)}`;

function and(items: readonly string[]): string {
  if (items.length <= 1) return items.join("");
  return `${items.slice(0, -1).join(", ")} and ${items.at(-1) ?? ""}`;
}

/** The fewest widest columns that take half the printed width, first to last; none where that takes more than three. */
function widestOf(sheet: SheetModel, right: number): number[] {
  const cols = Array.from({ length: right }, (_, i) => i + 1);
  const total = cols.reduce((n, c) => n + columnPoints(sheet, c), 0);
  const wide: number[] = [];
  let sum = 0;
  for (const c of [...cols].sort((a, b) => columnPoints(sheet, b) - columnPoints(sheet, a))) {
    if (sum >= total / 2) break;
    wide.push(c);
    sum += columnPoints(sheet, c);
  }
  return wide.length > 3 ? [] : wide.sort((a, b) => a - b);
}

/** "E and F are 56 and 108 wide"; null for no column. */
function widestText(sheet: SheetModel, wide: readonly number[]): string | null {
  if (wide.length === 0) return null;
  const widths = wide.map((c) => String(sheet.cols.get(c)?.size ?? sheet.defaultWidth));
  return `${and(wide.map((c) => columnLetters(c)))} ${wide.length === 1 ? "is" : "are"} ${and(widths)} wide`;
}

/** "page 3 of 3 down prints nothing but its repeated rows: rows 120 to 163 show nothing". */
function blankText(
  b: { readonly first: number; readonly page: number },
  down: number,
  bottom: number,
  sheet: SheetModel,
): string {
  const pages = b.page === down ? `page ${down}` : `pages ${b.page} to ${down}`;
  const only = sheet.print.titleRows === null ? "" : " but its repeated rows";
  return `${pages} of ${down} down ${b.page === down ? "prints" : "print"} nothing${only}: rows ${b.first} to ${bottom} show nothing`;
}

/** What makes the text that sets the width, or the `wide` columns, print larger, and how the sheet prints then. */
function wayOut(
  model: WorkbookModel,
  sheet: SheetModel,
  e: PrintEstimate,
  wide: readonly number[],
): string | null {
  const split = e.spill === null ? null : splitOf(model, sheet, e.spill);
  if (e.spill !== null && split !== null)
    return `${splitText(e.spill, split)}, so the sheet prints ${e.bare.wide === 1 ? "one page" : `${e.bare.wide} pages`} across at about ${e.bare.scale}%`;
  const wrap = wrapOf(model, sheet, e, wide);
  return wrap === null ? null : wrapText(wrap);
}

export function printPagesOf(model: WorkbookModel, sheet: SheetModel): PrintPages {
  const e = printEstimate(model, sheet);
  const right = e.across.at(-1)?.last ?? 1;
  const bottom = e.bottom;
  const lone =
    e.down > 1 && e.lastRows <= 3
      ? e.lastRows === 1
        ? `row ${bottom}`
        : `rows ${bottom - e.lastRows + 1}:${bottom}`
      : null;
  const wide = e.fitWidth && e.scale < FAINT ? widestOf(sheet, right) : [];
  const small = wayOut(model, sheet, e, wide);
  return {
    sheet: sheet.name,
    paper: e.paper,
    wide: e.across.length,
    tall: e.down,
    scale: e.scale,
    ...(e.mac === undefined ? {} : { mac: { tall: e.mac.down, scale: e.mac.scale } }),
    columns: e.across.map((p) => span(p.first, p.last)),
    widest: widestText(sheet, wide),
    spill:
      e.spill === null
        ? null
        : `${formatA1({ top: e.spill.at.row, left: e.spill.at.col, bottom: e.spill.at.row, right: e.spill.at.col }, null)}'s text runs to column ${columnLetters(e.spill.to)}`,
    ...(small === null ? {} : { split: small }),
    charts: e.charts.flatMap((c) => [
      ...(c.pages.length > 1
        ? [`chart ${c.chart} at ${formatA1(c.at, null)} on pages ${and(c.pages.map(String))} across`]
        : []),
      ...(c.down.length > 1
        ? [
            `chart ${c.chart} at ${formatA1(c.at, null)} cut across pages ${and(c.down.map(String))} down`,
          ]
        : []),
    ]),
    lastRows: lone,
    titles: sheet.print.titleRows !== null,
    ...(sheet.print.titleCols === null
      ? {}
      : { left: span(sheet.print.titleCols.first, sheet.print.titleCols.last) }),
    ...(e.blank === null
      ? {}
      : {
          blank: blankText(e.blank, e.down, bottom, sheet),
          blankRows: { first: e.blank.first, last: bottom },
        }),
  };
}
