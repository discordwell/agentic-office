// Columns made wider, in the copy LibreOffice draws, for the numbers it draws as ###: the face it draws a missing one
// with is often wider, so a number that fits its column in Excel does not fit there. A width is in the file's own
// unit, digits of the workbook's default font. The file itself is never changed.
import type { OpenDocument } from "@agentic-office/contracts";
import type { SheetKey, XfIndex } from "@agentic-office/types";
import type { PartEdit } from "../core/opc/index.ts";
import { tokensOf } from "../core/refs/sheet-xml.ts";
import { shownText } from "../core/regions/shown.ts";
import { colsSplice } from "../core/sheet-write/layout.ts";
import { cellPrefix } from "../core/sheet-write/rows.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../core/sml/index.ts";
import { spliceXml } from "../core/xml/index.ts";

/** Each sheet's columns to draw wider, and how wide. */
export type Widths = ReadonlyMap<SheetKey, ReadonlyMap<number, number>>;

/** The widest a digit, and a mark between digits, comes in the faces LibreOffice falls back on, in em. */
const DIGIT_EM = 0.7;
const MARK_EM = 0.4;
/** A digit of the default font at 1 pt, in points: 7 pixels at 11 pt. */
const UNIT = 5.25 / 11;
/** The room around a cell's text, in points. */
const PAD = 5;
/** A column whose number does not show is made at least this much wider; more where the number is not known. */
const LEAST = 1.25;
const UNKNOWN = 1.6;

/** The width the cell's columns need for its number, in digits, `have` being what they are. */
function needed(model: WorkbookModel, c: CellModel, have: number): number {
  if (c.cached === null && c.input.kind === "formula") return have * UNKNOWN;
  const size = model.styles.classOf(c.xf)?.font.size ?? 11;
  const base = model.styles.classOf(0 as XfIndex)?.font.size ?? 11;
  const em = [...shownText(c, model).shown].reduce(
    (sum, ch) => sum + (/[\s.,:;'()-]/u.test(ch) ? MARK_EM : DIGIT_EM),
    0,
  );
  return Math.max(have * LEAST, (em * size + PAD) / (UNIT * base));
}

/** `before` with each of `cells`' columns wide enough for its number; a merged cell's first column takes what it lacks. */
export function widened(
  model: WorkbookModel,
  before: Widths,
  cells: readonly { readonly sheet: SheetModel; readonly cell: CellModel }[],
): Widths {
  const out = new Map([...before].map(([k, cols]) => [k, new Map(cols)] as const));
  for (const { sheet, cell } of cells) {
    const { row, col } = cell.at;
    const widthOf = (c: number): number => sheet.cols.get(c)?.size ?? sheet.defaultWidth;
    const merge = sheet.merges.find((m) => m.top === row && m.left === col);
    let have = 0;
    for (let c = col; c <= (merge?.right ?? col); c++) have += widthOf(c);
    const cols = out.get(sheet.key) ?? new Map<number, number>();
    const to = widthOf(col) + needed(model, cell, have) - have;
    out.set(sheet.key, cols.set(col, Math.max(cols.get(col) ?? 0, to)));
  }
  return out;
}

/** The parts of the sheets with these columns at their widths. */
export function widthEdits(doc: OpenDocument, model: WorkbookModel, widths: Widths): PartEdit[] {
  return model.sheets.flatMap((sheet) => {
    const cols = widths.get(sheet.key);
    if (cols === undefined || sheet.part === null) return [];
    const t = tokensOf(doc, sheet.part);
    const set = new Map(
      [...cols].map(([col, w]) => [
        col,
        (attrs: Map<string, string>) => {
          attrs.set("width", w.toFixed(2));
          attrs.set("customWidth", "1");
        },
      ]),
    );
    return [{ part: sheet.part, text: spliceXml(t.source, [colsSplice(t, set, cellPrefix(t))]) }];
  });
}
