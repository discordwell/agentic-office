// The sheets as a workbook's file: each table from A1, its heading rows bold, frozen and printed atop each page, its
// columns as wide as their words, a heading over several cells merged as printed, and a code that reads as a number
// (0017, a year over a column) marked as meant, so Excel hangs no warning on it.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters, type FormatProps, type XfIndex } from "@agentic-office/types";
import { savePackage, type PartEdit } from "../../core/opc/index.ts";
import { displaySize, type PdfModel } from "../../core/pdf/read/index.ts";
import { childNamed, tokensOf } from "../../core/refs/sheet-xml.ts";
import { INDENT_STEP, PADDING, widthFor } from "../../core/regions/widths.ts";
import { StringTable, StyleWriter, writeCells, type CellChange } from "../../core/sheet-write/index.ts";
import { layoutEdit } from "../../core/sheet-write/layout.ts";
import { slot } from "../../core/sheet-write/page-settings.ts";
import { printEdits } from "../../core/sheet-write/print.ts";
import { cellPrefix } from "../../core/sheet-write/rows.ts";
import { NO_PRINT, type SheetModel } from "../../core/sml/index.ts";
import { spliceXml, type XmlSplice } from "../../core/xml/index.ts";
import { model, replaced, withSheets } from "../../workbook/start.ts";
import { AIR, widthOf } from "../../workbook/tables.ts";
import { dayOf } from "./day.ts";
import { figureOf } from "./figure.ts";
import type { BookCell, BookSheet } from "./sheets.ts";

const NARROW = 8;
/** Widest a column goes before its words wrap. */
const WIDE = 48;
/** A heading longer than its column's words goes on two lines. */
const HEAD = 14;
/** Digits of Excel's default font a page across takes, upright, inside Excel's margins. */
const ACROSS = 90;

export const cellName = (row: number, col: number): string => `${columnLetters(col + 1)}${row + 1}`;

const longest = (words: string): number => Math.max(...words.split(/\s+/u).map((w) => widthOf(w, true)));

/** The column width a cell's words ask for on one line, or a long heading's on two. */
function needOf(c: BookCell, head: number): number {
  const need = widthOf(c.words, c.bold || c.row < head);
  const lines = c.row < head && need > HEAD ? Math.max(HEAD, longest(c.words), need / 2 + 2) : need;
  return lines + PADDING + AIR + c.indent * INDENT_STEP;
}

/** Each column's width; a merged heading wider than its columns widens the last. */
function widthsOf(s: BookSheet): number[] {
  const widths = Array.from({ length: s.cols }, (_, j) => {
    const own = s.cells.filter((c) => c.col === j && c.cols === 1);
    return Math.max(NARROW, widthFor(Math.max(0, ...own.map((c) => needOf(c, s.head))), WIDE));
  });
  for (const c of s.cells.filter((x) => x.cols > 1 && x.row < s.head)) {
    const last = c.col + c.cols - 1;
    const room = widths.slice(c.col, last + 1).reduce((a, b) => a + b, 0);
    const more = Math.min(WIDE, longest(c.words) + PADDING + AIR) - room;
    if (more > 0) widths[last] = (widths[last] ?? NARROW) + Math.ceil(more);
  }
  return widths;
}

const ALIGN = { left: "left", right: "right", centre: "center" } as const;

function propsOf(c: BookCell, head: number, width: number): FormatProps {
  const own = c.value.k === "words" ? "left" : "right";
  const wraps = c.value.k === "words" && c.cols === 1 && needOf(c, 0) - AIR > width;
  return {
    ...(c.value.k === "words" ? {} : { numberFormat: c.value.format }),
    ...(c.row < head || c.bold ? { bold: true } : {}),
    ...(c.row < head ? { align: ALIGN[c.align], wrap: true } : ALIGN[c.align] === own ? {} : { align: ALIGN[c.align] }),
    ...(wraps ? { wrap: true } : {}),
    ...(c.indent > 0 ? { indent: c.indent } : {}),
  };
}

/** Words Excel would read as a number or a date if they were typed: it marks such a cell unless told they are meant. */
const readsAsNumber = (c: BookCell): boolean => c.value.k === "words" && (figureOf(c.words) !== null || dayOf(c.words) !== null || /^\d+$/u.test(c.words));

const AFTER_MERGES = ["phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "tableParts", "extLst"];

/** The sheet's merged cells and the codes meant as words, written in its part. */
function marksEdit(doc: OpenDocument, sheet: SheetModel, s: BookSheet): PartEdit | null {
  const merged = s.cells.filter((c) => c.cols > 1 || c.rows > 1).map((c) => `${cellName(c.row, c.col)}:${cellName(c.row + c.rows - 1, c.col + c.cols - 1)}`);
  const codes = s.cells.filter(readsAsNumber).map((c) => cellName(c.row, c.col));
  if (sheet.part === null || merged.length + codes.length === 0) return null;
  const t = tokensOf(doc, sheet.part);
  const p = cellPrefix(t);
  const splices: XmlSplice[] = [];
  const put = (after: readonly string[], text: string): void => {
    const at = slot(t, t.root, after);
    splices.push({ from: at, to: at, text });
  };
  if (merged.length > 0) put(AFTER_MERGES, `<${p}mergeCells count="${merged.length}">${merged.map((r) => `<${p}mergeCell ref="${r}"/>`).join("")}</${p}mergeCells>`);
  if (codes.length > 0)
    put(AFTER_MERGES.slice(AFTER_MERGES.indexOf("ignoredErrors") + 1), `<${p}ignoredErrors><${p}ignoredError sqref="${codes.join(" ")}" numberStoredAsText="1"/></${p}ignoredErrors>`);
  if (childNamed(t, t.root, "mergeCells") !== undefined) throw new RangeError("the starter has merged cells");
  return { part: sheet.part, text: spliceXml(t.source, splices) };
}

/** The paper number of a PDF's pages: A4 or Letter; null for another size. */
function paperOf({ pages }: PdfModel): number | null {
  const [first] = pages;
  if (first === undefined) return null;
  const { w, h } = displaySize(first);
  const is = (short: number, long: number): boolean => Math.abs(Math.min(w, h) - short) < 4 && Math.abs(Math.max(w, h) - long) < 4;
  return is(595, 842) ? 9 : is(612, 792) ? 1 : null;
}

/** A workbook of the sheets, on the PDF's paper. */
export function bookFile(sheets: readonly BookSheet[], pdf: PdfModel): Uint8Array {
  let doc = withSheets(sheets.map((s) => s.name));
  const each = (edit: (sheet: SheetModel, s: BookSheet, k: number) => readonly (PartEdit | null)[]): void => {
    const m = model(doc);
    const edits = sheets.flatMap((s, k) => {
      const sheet = m.sheets[k];
      if (sheet === undefined) throw new RangeError(`sheet ${k} was not added`);
      return edit(sheet, s, k);
    });
    doc = replaced(doc, edits.filter((e) => e !== null));
  };
  const widths = sheets.map(widthsOf);
  each((sheet, s, k) => [layoutEdit(doc, sheet, new Map((widths[k] ?? []).map((w, j) => [j + 1, w])), { rows: s.head, cols: 0 })]);
  const m = model(doc);
  const strings = new StringTable(doc, m);
  const styles = new StyleWriter(doc, m);
  const changes = sheets.flatMap((s, k) => {
    const key = m.sheets[k]?.key;
    if (key === undefined) throw new RangeError(`sheet ${k} was not added`);
    return s.cells.map((c): CellChange => {
      const xf = styles.withProps(0 as XfIndex, propsOf(c, s.head, widths[k]?.[c.col] ?? WIDE));
      const at = { sheet: key, row: c.row + 1, col: c.col + 1 };
      return { at, xf, content: c.value.k === "words" ? { kind: "text", s: c.value.text } : { kind: "number", n: c.value.n } };
    });
  });
  doc = replaced(doc, [...writeCells(doc, m, changes, strings), strings.edit(), styles.edit()].filter((e) => e !== null));
  each((sheet, s) => [marksEdit(doc, sheet, s)]);
  const paper = paperOf(pdf);
  const now = model(doc);
  const asks = sheets.flatMap((s, index) => {
    const sheet = now.sheets[index];
    const landscape = (widths[index] ?? []).reduce((a, b) => a + b, 0) > ACROSS;
    const titleRows = s.head === 0 ? null : { first: 1, last: s.head };
    return sheet === undefined ? [] : [{ sheet, index, to: { ...NO_PRINT, titleRows, fitWidth: true, landscape, page: { ...NO_PRINT.page, paper } } }];
  });
  return savePackage(replaced(doc, printEdits(doc, now, asks)));
}
