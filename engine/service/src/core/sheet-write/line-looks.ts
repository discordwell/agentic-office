// Whole rows' and columns' looks in a worksheet part, as Excel writes them (ECMA-376 Part 1, 18.3.1.13 col and
// 18.3.1.73 row): a column's xf as its <col>'s style, with the sheet's default width where the entry gives none, as
// Excel writes a column given a look and no width; a row's as its <row>'s s with customFormat="1", a row the part
// lacks placed in row order with no cells. Every other character of the part is kept.
import type { OpenDocument } from "@agentic-office/contracts";
import type { XfIndex } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { tokensOf } from "../refs/sheet-xml.ts";
import type { LineWrite } from "../sheet-ops/context.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { spliceXml } from "../xml/index.ts";
import { colsSplice } from "./layout.ts";
import { rowTagSplices } from "./row-tags.ts";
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

/** Each sheet's part with the looks `lines` give its whole rows and columns. */
export function lineLooksEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  lines: readonly LineWrite[],
): PartEdit[] {
  const edits: PartEdit[] = [];
  for (const sheet of model.sheets) {
    const mine = lines.filter((l) => l.line.sheet === sheet.key);
    if (mine.length === 0) continue;
    if (sheet.part === null) throw new RangeError(`sheet ${sheet.name} has no part to write`);
    const of = (axis: LineWrite["line"]["axis"]): Map<number, XfIndex> =>
      new Map(mine.filter((l) => l.line.axis === axis).map((l) => [l.line.n, l.xf]));
    const [rows, cols] = [of("rows"), of("cols")];
    const t = tokensOf(doc, sheet.part);
    const p = cellPrefix(t);
    const splices = [
      ...(cols.size === 0 ? [] : [colsSplice(t, colSets(sheet, cols), p)]),
      ...rowTagSplices(t, new Map([...rows].map(([n, xf]) => [n, { s: String(xf), customFormat: "1" }])), p),
    ];
    edits.push({ part: sheet.part, text: spliceXml(t.source, splices) });
  }
  return edits;
}
