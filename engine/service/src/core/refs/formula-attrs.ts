// The formula_attrs holder: the ref of each shared, array and data-table master on the changed sheet, and a data
// table's r1 and r2 input cells. Only the master carries ref, so a group or an array the change moves whole moves
// its ref with its cells. A shared group the change cuts was expanded first, and an array or a data table it cuts
// refused the op, so a ref here is wholly before the line or wholly moved. A deleted input cell of a data table is
// a broken reference.
import { quoteSheet, type CellAt } from "@agentic-office/types";
import { rowOf, sheetXml, type CellRows, type SheetModel } from "../sml/index.ts";
import { addressAt } from "../sheet-ops/context.ts";
import type { XmlSplice, XmlTokens } from "../xml/index.ts";
import { PieceText } from "./piece-rows.ts";
import { areaOfText, areaText, attrAt, attrSplice, cellOfText, cellText, rowsFrom } from "./sheet-xml.ts";
import { isUnreached } from "./unreached.ts";
import { isDeleted, sameArea, shiftArea, shiftCell } from "./span.ts";
import {
  EditsBuilder,
  NO_EDITS,
  type HolderBook,
  type HolderChange,
  type HolderResult,
  type ReferenceHolder,
} from "./types.ts";

type Place = Pick<CellAt, "row" | "col">;
interface Pass {
  readonly book: HolderBook;
  readonly sheet: SheetModel;
  readonly c: HolderChange;
  readonly out: EditsBuilder;
  /** Those of the piece gone through. */
  readonly splices: XmlSplice[];
}

/** Where a formula's attributes stand: `value` as it is written, null for one it has not. */
interface Attributes {
  value(name: string): string | null;
  splice(name: string, text: string): XmlSplice;
}

/** A data table's r1 and r2 through the change: moved, or a broken reference when the change deletes one. True when
 * one moved. */
function inputCells(p: Pass, cell: Place, f: Attributes, ref: string): boolean {
  let moved = false;
  for (const input of ["r1", "r2"]) {
    const a = f.value(input);
    const at = a === null ? null : cellOfText(a);
    if (a === null || at === null) continue;
    const now = shiftCell(at, p.c);
    if (now === null)
      p.out.broken.push({
        at: addressAt(p.book.model, { sheet: p.sheet.key, row: cell.row, col: cell.col }),
        formula: `data table ${ref}`,
        reads: `${quoteSheet(p.sheet.name)}!${a}`,
        label: null,
      });
    else if (now.row !== at.row || now.col !== at.col) {
      p.splices.push(f.splice(input, cellText(now.row, now.col)));
      moved = true;
    }
  }
  return moved;
}

function master(p: Pass, cell: Place, f: Attributes): void {
  if (isDeleted(p.c, p.c.axis === "row" ? cell.row : cell.col)) return;
  const ref = f.value("ref");
  const area = ref === null ? null : areaOfText(ref);
  const moved = area === null ? null : shiftArea(area, { ...p.c, grow: null });
  if (area !== null && moved !== null && !sameArea(area, moved)) p.splices.push(f.splice("ref", areaText(moved)));
  if (f.value("t") !== "dataTable" || !inputCells(p, cell, f, ref ?? "")) return;
  // Its input, =TABLE(r1,r2), is not the formula shifter's: the effect declares it.
  const here = shiftCell(cell, p.c);
  if (here !== null) p.out.declared.push({ sheet: p.sheet.key, row: here.row, col: here.col });
}

const byTokens = (t: XmlTokens, f: number): Attributes => ({
  value: (name) => attrAt(t, f, name)?.value ?? null,
  splice: (name, text) => attrSplice(t, f, name, text),
});

function byPlaces(at: PieceText, n: number): Attributes {
  const value = (name: string): string | null => {
    const place = at.ofFormula(n, name);
    return place === null ? null : at.text.slice(place.from, place.to);
  };
  return { value, splice: (name, text) => ({ ...(at.ofFormula(n, name) as XmlSplice), text }) };
}

function rewrite(book: HolderBook, c: HolderChange): HolderResult {
  const sheet = book.model.sheets.find((s) => s.key === c.sheet);
  if (sheet?.part == null) return NO_EDITS;
  const isAsked = (x: CellRows): boolean => x.columns?.formulas.size !== 0 && !isUnreached(x, sheet.key, [c]);
  if (!sheet.cells.parts.some(isAsked)) return NO_EDITS;
  const { part, xml, pieced } = sheetXml(book.doc, sheet);
  const out = new EditsBuilder();
  for (const [k, piece] of pieced.pieces.entries()) {
    const own = sheet.cells.parts[k];
    if (own === undefined || !isAsked(own)) continue;
    const splices: XmlSplice[] = [];
    const p: Pass = { book, sheet, c, out, splices };
    if (own.columns?.isInOrder === true) {
      const over = [...own.columns.formulas].filter(([, f]) => f.t === "dataTable" || f.ref !== undefined);
      if (over.length === 0) continue;
      const at = new PieceText(piece.text, own.columns);
      for (const [n] of over) master(p, { row: rowOf(own.columns, n), col: own.columns.cols[n] ?? 0 }, byPlaces(at, n));
    } else {
      const t = xml.pieceTokens(piece);
      for (const row of rowsFrom(t, 0, t.count)) for (const cell of row.cells) if (cell.f !== undefined) master(p, cell, byTokens(t, cell.f));
    }
    if (splices.length > 0) out.pieces.push({ part, piece: k, splices: () => splices });
  }
  return out.done();
}

export const formulaAttrsHolder: ReferenceHolder = {
  kind: "formula_attrs",
  ops: ["shift"],
  rewrite,
};
