// The copy of a workbook LibreOffice draws: only the sheets that print visible, a wide one set one page wide, the cells
// whose formula it cannot be trusted with holding their stored values (sheet-values.ts), the columns whose numbers it
// drew as ### wider (sheet-widths.ts), the pages that show only colours of a sheet's grid made to print
// (sheet-shaded.ts), the line ends of printed headers as new lines (sheet-headers.ts), and the Normal style where the
// file names none (sheet-styles.ts). The file is never changed.
import type { OpenDocument } from "@agentic-office/contracts";
import { replaceParts, savePackage, type PartEdit } from "../core/opc/index.ts";
import { printingOnly } from "../core/sheet-write/index.ts";
import { printEdits, type PrintAsk } from "../core/sheet-write/print.ts";
import type { CellModel, WorkbookModel } from "../core/sml/index.ts";
import { headerEdits } from "./sheet-headers.ts";
import { shadedEdits } from "./sheet-shaded.ts";
import { normalEdits } from "./sheet-styles.ts";
import { storedEdits } from "./sheet-values.ts";
import { widthEdits, type Widths } from "./sheet-widths.ts";

export interface CopyAsk {
  /** The places of the sheets that print; null for the ones the file shows. */
  readonly printing: readonly number[] | null;
  readonly fits: readonly PrintAsk[];
  /** The cells handed over as their stored value alone. */
  readonly stored: readonly CellModel[];
  /** The columns drawn wider than the file sets them (sheet-widths.ts). */
  readonly widths: Widths;
}

/** The copy, `bytes` itself when nothing is to change, or why it cannot be written. */
export function sheetCopy(
  doc: OpenDocument,
  model: WorkbookModel,
  ask: CopyAsk,
  bytes: Uint8Array,
): Uint8Array | string {
  // Each step edits the parts the one before it wrote.
  const steps: ((d: OpenDocument) => PartEdit[])[] = [
    (d) => normalEdits(d, model),
    (d) => headerEdits(d, model),
    (d) => storedEdits(d, model, ask.stored),
    (d) => shadedEdits(d, model, ask.printing, ask.fits),
    (d) => widthEdits(d, model, ask.widths),
    (d) => {
      const shown = printingOnly(d, model, ask.printing, null);
      return [...printEdits(d, model, ask.fits), ...(shown === null ? [] : [shown])];
    },
  ];
  let made = doc;
  for (const step of steps) {
    const edits = step(made);
    if (edits.length === 0) continue;
    const edited = replaceParts(made, edits);
    if (!edited.ok) return edited.refusal.detail;
    made = edited.doc;
  }
  return made === doc ? bytes : savePackage(made);
}
