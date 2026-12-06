// sheet.read as the model reads it: a header first and an END line last, which says complete or gives the next
// call. A read of the whole workbook is the map, with the workbook's header lines; a read of one sheet of several
// starts READ and prints that sheet. The arm picks X-A or X-B and whether classes print; the value is the same in
// every arm, so X-A and X-B differ only in how cells print.
import type { CallRenderer } from "@agentic-office/tools";
import type {
  SheetFooter,
  SheetProjection,
  SheetView,
  SheetViewSwitches,
} from "../sheet/projection.ts";
import { DATA_NOTICE } from "../view/lines.ts";
import { plural, spanText } from "./cells.ts";
import { changedLines, mapHeaderLines, stylesLine, workbookLine } from "./header.ts";
import { plainSheetLines, regionSheetLines, type SheetWords } from "./sheets.ts";

function sheetLines(s: SheetView, arm: SheetViewSwitches, w: SheetWords): string[] {
  if (arm.view === "x_b") return plainSheetLines(s, false);
  return s.view === "cells" ? plainSheetLines(s, true) : regionSheetLines(s, w);
}

function rowsText(f: SheetFooter["sheets"][number]): string {
  return f.first === null || f.last === null
    ? "no rows"
    : `rows ${f.first} to ${f.last}${f.of === null ? "" : ` of ${spanText(f.of)}`}`;
}

function nextText(f: SheetFooter, r: CallRenderer): string {
  return f.next === null ? "" : ` · next: ${r.call("sheet.read", { ...f.next })}`;
}

// A sheet the map had no room for has no rows and is not complete: those are counted, not listed, and the next call
// names the first sheet not read through.
function mapEnd(p: SheetProjection, r: CallRenderer): string {
  const f = p.footer;
  const unread = f.sheets.filter((s) => !s.complete && s.first === null).length;
  const listed = f.sheets.filter((s) => s.complete || s.first !== null);
  const parts = listed.map((s) =>
    s.complete ? `${s.sheet} complete` : `${s.sheet} ${rowsText(s)}`,
  );
  if (unread > 0) parts.push(`${plural(unread, "sheet")} not shown`);
  const state = f.sheets.every((s) => s.complete) ? "complete" : parts.join(" · ");
  return `END read · ${state}${nextText(f, r)} · draft ${p.header.draft}`;
}

function readEnd(p: SheetProjection, r: CallRenderer): string {
  const f = p.footer;
  const s = f.sheets[0];
  const rows = s === undefined ? "no rows" : rowsText(s);
  const more = s?.complete !== false ? "complete" : `more: yes${nextText(f, r)}`;
  return `END read · ${rows} · ${more} · draft ${p.header.draft}`;
}

/** A read of one sheet of several: READ, the notice, the classes it names, the sheet. */
function readLines(p: SheetProjection, arm: SheetViewSwitches, r: CallRenderer): string[] {
  const h = p.header;
  const sheet = p.sheets[0];
  const foot = p.footer.sheets[0];
  const first = `READ "${h.doc}" · sheet "${sheet?.sheet ?? ""}" · draft ${h.draft} · ${foot === undefined ? "no rows" : rowsText(foot)}`;
  const styles = arm.view === "x_a" && arm.classes ? stylesLine(h) : null;
  const words: SheetWords = { classes: arm.classes, defaultClass: h.defaultClass, render: r };
  return [
    first,
    DATA_NOTICE,
    ...changedLines(h),
    ...(styles === null ? [] : [styles]),
    ...(sheet === undefined ? [] : sheetLines(sheet, arm, words)),
    readEnd(p, r),
  ];
}

function mapLines(p: SheetProjection, arm: SheetViewSwitches, r: CallRenderer): string[] {
  const words: SheetWords = {
    classes: arm.classes,
    defaultClass: p.header.defaultClass,
    render: r,
  };
  return [
    workbookLine(p.header),
    ...mapHeaderLines(p.header, arm.view === "x_a" && arm.classes),
    ...p.sheets.flatMap((s) => sheetLines(s, arm, words)),
    mapEnd(p, r),
  ];
}

/** The map of a workbook: every sheet the value holds, under the workbook's header lines. doc.outline prints it. */
export function renderWorkbookMap(
  p: SheetProjection,
  arm: SheetViewSwitches,
  budgetChars: number,
  r: CallRenderer,
): string {
  return fit(mapLines(p, arm, r), budgetChars, mapEnd(p, r));
}

/** A read result: the map when the value holds every sheet of the workbook, else one sheet's READ. */
export function renderSheetProjection(
  p: SheetProjection,
  arm: SheetViewSwitches,
  budgetChars: number,
  r: CallRenderer,
): string {
  if (p.sheets.length >= p.header.sheets.length) return renderWorkbookMap(p, arm, budgetChars, r);
  return fit(readLines(p, arm, r), budgetChars, readEnd(p, r));
}

// The builder sizes each window to the budget by rendering it; this cut is the backstop. It drops whole lines before
// the END line and says so, so a cut result never reads as complete.
function fit(lines: readonly string[], budgetChars: number, end: string): string {
  const text = lines.join("\n");
  if (text.length <= budgetChars) return text;
  const body = lines.slice(0, -1);
  const cut = end.replace(/^END read · (?:complete · )?/u, "END read · not complete · ");
  const tail = (dropped: number): string[] => [`${dropped} lines left out to fit this result`, cut];
  let keep = body.length;
  const size = (k: number): number =>
    [...body.slice(0, k), ...tail(body.length - k)].join("\n").length;
  while (keep > 1 && size(keep) > budgetChars) keep--;
  return [...body.slice(0, keep), ...tail(body.length - keep)].join("\n");
}
