// The pieces of a sheet's rows that a change of lines leaves as they are: none of their cells moves, and their formulas
// name no line that does. A row put in at the end of a long list reaches its last piece and no other.
import type { SheetKey } from "@agentic-office/types";
import type { LineChange } from "../formula/index.ts";
import type { DraftCoordinates, OpenDocument } from "@agentic-office/contracts";
import { LazyXml, packagePart } from "../opc/index.ts";
import { once, rowsApart, type CellRows, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { tokenAt, type XmlTokens } from "../xml/index.ts";
import type { Change } from "./span.ts";
import { areaOfText, rowsFrom, rowsOf, sheetDataOf, type RowEl } from "./sheet-xml.ts";

/** The last row that formulas of a piece name; 0 for none, and Infinity where their texts do not say. */
const lastNamed = (p: CellRows): number =>
  once(p, "last row named", [], () => {
    const { columns: c, forms } = p;
    if (c === undefined || forms === undefined) return Infinity;
    let last = 0;
    for (const { parsed, rows } of forms.keys()) last = !parsed || rows === null ? Infinity : Math.max(last, rows.fixed, c.bottom + rows.down);
    for (const f of c.formulas.values())
      for (const x of [f.ref, f.r1, f.r2]) if (x !== undefined) last = Math.max(last, areaOfText(x)?.bottom ?? Infinity);
    return last;
  });

type Lines = Pick<LineChange, "sheet" | "axis" | "at"> & { readonly grow?: Change["grow"] };

/** Whether the changes, one after the other, leave each cell of the piece where it is and each formula as it reads. */
export const isUnreached = (p: CellRows, sheet: SheetKey, changes: readonly Lines[]): boolean =>
  changes.every((c) => {
    const [bottom, named] = [p.columns?.bottom ?? Infinity, lastNamed(p)];
    if (c.axis === "col") return c.sheet !== sheet && named === 0;
    // A span that ends right above new rows may grow over them (span.ts).
    return (c.sheet !== sheet || bottom < c.at) && named < Math.min(c.at, c.grow?.last ?? Infinity);
  });

/**
 * The rows of a sheet to look at against another state of its workbook: all but those that the changes between the two
 * leave as they are, and that stand in pieces both have. Asked of either state it is the same pieces that are left out.
 */
export function rowsToCompare(sheet: SheetModel, other: WorkbookModel, changes: readonly Pick<DraftCoordinates, "shifts" | "renames" | "removed">[]): readonly number[] {
  const was = changes.some((c) => c.renames.length + c.removed.length > 0) ? undefined : other.sheets.find((x) => x.key === sheet.key)?.cells;
  if (was === undefined) return sheet.cells.rowNumbers();
  const shifts = changes.flatMap((c) => c.shifts);
  if (shifts.length === 0) return rowsApart(sheet.cells, was).was;
  const shared = new Set(was.parts);
  return sheet.cells.parts.flatMap((p) => (shared.has(p) && isUnreached(p, sheet.key, shifts) ? [] : p.rowNumbers()));
}

/** The rows of the sheet that stand in the pieces asked for; all of them where one may take its number from the row before it. */
export function rowsAsked(doc: OpenDocument, sheet: SheetModel, t: XmlTokens, asked: (p: CellRows) => boolean): RowEl[] {
  const xml = sheet.part === null ? null : packagePart(doc, sheet.part)?.xml;
  const pieced = xml instanceof LazyXml ? xml.pieced : null;
  const { parts } = sheet.cells;
  if (pieced === null || pieced.pieces.length !== parts.length || parts.some((p) => p.columns?.isInOrder !== true)) return rowsOf(t, sheetDataOf(t));
  let at = pieced.head.length;
  return pieced.pieces.flatMap((piece, k) => {
    const from = at;
    at += piece.length;
    return asked(parts[k] as CellRows) ? rowsFrom(t, tokenAt(t, from), tokenAt(t, at)) : [];
  });
}
