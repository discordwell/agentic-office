// The formula_attrs holder: the ref of each shared, array and data-table master on the changed sheet, and a data
// table's r1 and r2 input cells. Only the master carries ref, so a group or an array the change moves whole moves
// its ref with its cells. A shared group the change cuts was expanded first, and an array or a data table it cuts
// refused the op, so a ref here is wholly before the line or wholly moved. A deleted input cell of a data table is
// a broken reference.
import { quoteSheet, type PartName } from "@agentic-office/types";
import type { CellRows, SheetModel } from "../sml/index.ts";
import { addressAt } from "../sheet-ops/context.ts";
import type { XmlTokens } from "../xml/index.ts";
import {
  areaOfText,
  areaText,
  attrAt,
  attrSplice,
  cellOfText,
  cellText,
  tokensOf,
  type CellEl,
} from "./sheet-xml.ts";
import { isUnreached, rowsAsked } from "./unreached.ts";
import { isDeleted, sameArea, shiftArea, shiftCell } from "./span.ts";
import {
  EditsBuilder,
  NO_EDITS,
  type HolderBook,
  type HolderChange,
  type HolderResult,
  type ReferenceHolder,
} from "./types.ts";

interface Pass {
  readonly book: HolderBook;
  readonly sheet: SheetModel & { readonly part: PartName };
  readonly t: XmlTokens;
  readonly c: HolderChange;
  readonly out: EditsBuilder;
}

/** A data table's r1 and r2 through the change: moved, or a broken reference when the change deletes one. True when
 * one moved. */
function inputCells(p: Pass, cell: CellEl, f: number, ref: string): boolean {
  let moved = false;
  for (const input of ["r1", "r2"]) {
    const a = attrAt(p.t, f, input);
    const at = a === null ? null : cellOfText(a.value);
    if (a === null || at === null) continue;
    const now = shiftCell(at, p.c);
    if (now === null)
      p.out.broken.push({
        at: addressAt(p.book.model, { sheet: p.sheet.key, row: cell.row, col: cell.col }),
        formula: `data table ${ref}`,
        reads: `${quoteSheet(p.sheet.name)}!${a.value}`,
        label: null,
      });
    else if (now.row !== at.row || now.col !== at.col) {
      p.out.splice(p.sheet.part, attrSplice(p.t, f, input, cellText(now.row, now.col)));
      moved = true;
    }
  }
  return moved;
}

function master(p: Pass, cell: CellEl): void {
  const f = cell.f;
  if (f === undefined || isDeleted(p.c, p.c.axis === "row" ? cell.row : cell.col)) return;
  const ref = attrAt(p.t, f, "ref");
  const area = ref === null ? null : areaOfText(ref.value);
  const moved = area === null ? null : shiftArea(area, { ...p.c, grow: null });
  if (area !== null && moved !== null && !sameArea(area, moved))
    p.out.splice(p.sheet.part, attrSplice(p.t, f, "ref", areaText(moved)));
  if (attrAt(p.t, f, "t")?.value !== "dataTable" || !inputCells(p, cell, f, ref?.value ?? ""))
    return;
  // Its input, =TABLE(r1,r2), is not the formula shifter's: the effect declares it.
  const here = shiftCell(cell, p.c);
  if (here !== null) p.out.declared.push({ sheet: p.sheet.key, row: here.row, col: here.col });
}

function rewrite(book: HolderBook, c: HolderChange): HolderResult {
  const sheet = book.model.sheets.find((s) => s.key === c.sheet);
  const part = sheet?.part;
  if (sheet === undefined || part == null) return NO_EDITS;
  const isAsked = (x: CellRows): boolean => x.columns?.formulas.size !== 0 && !isUnreached(x, sheet.key, [c]);
  if (!sheet.cells.parts.some(isAsked)) return NO_EDITS;
  const t = tokensOf(book.doc, part);
  const p: Pass = { book, sheet: { ...sheet, part }, t, c, out: new EditsBuilder() };
  for (const row of rowsAsked(book.doc, sheet, t, isAsked)) for (const cell of row.cells) master(p, cell);
  return p.out.done();
}

export const formulaAttrsHolder: ReferenceHolder = {
  kind: "formula_attrs",
  ops: ["shift"],
  rewrite,
};
