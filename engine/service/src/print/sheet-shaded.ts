// The pages of a sheet that show the colours of its grid and no value, a plan's bars under the dates of the page above,
// made to print in the copy LibreOffice draws: it leaves out a page on which no cell holds anything, whatever a fill or
// a colour rule shows there. An empty cell or two of each such page is given a formula that shows nothing, which it
// prints the page for. A rule that tests its own cell for being empty can colour those cells otherwise. The file itself
// is never changed.
import type { OpenDocument } from "@agentic-office/contracts";
import type { XfIndex } from "@agentic-office/types";
import type { PartEdit } from "../core/opc/index.ts";
import { emptyPages } from "../core/printing/index.ts";
import type { PrintAsk } from "../core/sheet-write/print.ts";
import { StringTable, writeCells } from "../core/sheet-write/index.ts";
import { readWorkbook, type SheetModel, type WorkbookModel } from "../core/sml/index.ts";

const NOTHING = { kind: "formula", stored: '""' } as const;

/**
 * The sheets at `printing`, null for the ones the file shows, with that formula on each page of colours alone; `doc` as
 * the copy stands, `model` as the file was read.
 */
export function shadedEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  printing: readonly number[] | null,
  fits: readonly PrintAsk[],
): PartEdit[] {
  const prints = (s: SheetModel, i: number): boolean =>
    s.kind === "worksheet" && s.part !== null && (printing === null ? s.state === "visible" : printing.includes(i));
  const changes = model.sheets.filter(prints).flatMap((s) => {
    const fit = fits.find((f) => f.sheet === s);
    const set = fit === undefined ? s : { ...s, print: fit.to };
    return emptyPages(model, set).shaded.map((at) => {
      const had = s.cells.get(at.row, at.col);
      const xf = s.rows.get(at.row)?.xf ?? s.cols.get(at.col)?.xf ?? (0 as XfIndex);
      return { at, content: NOTHING, ...(had === undefined ? { xf } : {}) };
    });
  });
  if (changes.length === 0) return [];
  // The part may be written anew since `model` was read, and a cell is written where its text stands.
  const now = readWorkbook(doc);
  return now.ok ? writeCells(doc, now.model, changes, new StringTable(doc, now.model)) : [];
}
