// Whole rows' and columns' looks in a worksheet part, as Excel writes them (ECMA-376 Part 1, 18.3.1.13 col and
// 18.3.1.73 row): a column's xf as its <col>'s style, with the sheet's default width where the entry gives none, as
// Excel writes a column given a look and no width; a row's as its <row>'s s with customFormat="1", a row the part
// lacks placed in row order with no cells. Every other character of the part is kept.
import type { OpenDocument } from "@agentic-office/contracts";
import type { SheetKey, XfIndex } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { laidRound, roundOf, roundTokens, tokensOf } from "../refs/sheet-xml.ts";
import type { LineWrite } from "../sheet-ops/context.ts";
import { sheetXml, splicedPieces, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { spliceXml } from "../xml/index.ts";
import type { TextPiece } from "../xml/pieces.ts";
import { colsSplice } from "./layout.ts";
import { pieceTagSplices, rowTagSplices, type RowAttrs } from "./row-tags.ts";
import { cellPrefix } from "./rows.ts";

/** A column's style set on its <col>, which takes the sheet's default width when it gives none. */
function colSets(
  sheet: SheetModel,
  cols: ReadonlyMap<number, XfIndex>,
): Map<number, (attrs: Map<string, string>) => void> {
  return new Map(
    [...cols].map(([col, xf]) => [
      col,
      (attrs: Map<string, string>) => {
        attrs.set("style", String(xf));
        // Unrounded: the column keeps the very width it had.
        if (!attrs.has("width")) attrs.set("width", String(sheet.defaultWidth));
      },
    ]),
  );
}

/** A row's height as set by hand. */
export interface RowHeightGiven {
  readonly sheet: SheetKey;
  readonly row: number;
  readonly height: number;
}

/** Each sheet's part with the looks `lines` give its whole rows and columns, and the heights given its rows. */
export function lineLooksEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  lines: readonly LineWrite[],
  heights: readonly RowHeightGiven[] = [],
): PartEdit[] {
  const edits: PartEdit[] = [];
  for (const sheet of model.sheets) {
    const mine = lines.filter((l) => l.line.sheet === sheet.key);
    const tall = heights.filter((h) => h.sheet === sheet.key);
    if (mine.length + tall.length === 0) continue;
    if (sheet.part === null) throw new RangeError(`sheet ${sheet.name} has no part to write`);
    const of = (axis: LineWrite["line"]["axis"]): Map<number, XfIndex> =>
      new Map(mine.filter((l) => l.line.axis === axis).map((l) => [l.line.n, l.xf]));
    const [rows, cols] = [of("rows"), of("cols")];
    const tags = new Map<number, RowAttrs>(tall.map((h) => [h.row, { ht: String(h.height), customHeight: "1" }]));
    for (const [n, xf] of rows) tags.set(n, { ...tags.get(n), s: String(xf), customFormat: "1" });
    const pieced = roundOf(doc, sheet.part);
    if (pieced === null || pieced.pieces.length === 0) {
      const t = tokensOf(doc, sheet.part);
      const p = cellPrefix(t);
      const splices = [...(cols.size === 0 ? [] : [colsSplice(t, colSets(sheet, cols), p)]), ...rowTagSplices(t, tags, p)];
      edits.push({ part: sheet.part, text: spliceXml(t.source, splices) });
      continue;
    }
    const round = roundTokens(doc, sheet.part);
    const p = cellPrefix(round);
    const { xml } = sheetXml(doc, sheet);
    const by = new Map([...Map.groupBy(tags, ([n]) => sheet.cells.pieceOf(n))].map(([k, own]) => [k, pieceTagSplices(xml.pieceTokens(pieced.pieces[k] as TextPiece), new Map(own), p)] as const));
    edits.push({ part: sheet.part, pieced: { ...laidRound(pieced, cols.size === 0 ? [] : [colsSplice(round, colSets(sheet, cols), p)]), pieces: splicedPieces(pieced.pieces, by) } });
  }
  return edits;
}
