// The PDF arms: an arm file's [domain.pdf] table and the switches it gives DocPolicy.pdfView and DocPolicy.pdfArm.
// pdfSurfaceFor gives the engine's table for each set of formats a session holds, which createDocTools binds by name.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import { DECK_SHARED, DECK_TOOLS } from "../tools/deck-tools.ts";
import { DOC_TOOLS } from "../tools/index.ts";
import { heldOutputs } from "../tools/held-outputs.ts";
import { PDF_CHECK, PDF_FINISH, PDF_REVERT, PDF_SERVED, PDF_TOOLS } from "../tools/pdf-tools.ts";
import { SHEET_TOOLS } from "../tools/sheet-tools.ts";
import type { PdfViewSwitches } from "./projection.ts";

/** What DocPolicy.pdfArm returns, from the arm file. View and images are PdfViewSwitches. */
export interface PdfArmSwitches {
  /** pdf-label (T1). */
  readonly targets: "anchor" | "anchor_or_label";
  /** pdf-finish (T2). */
  readonly finishWithWrites: boolean;
  /** pdf-batch (T3). */
  readonly batchSentence: boolean;
}
/** An arm file's [domain.pdf] table as smol-toml parses it. A missing key takes pdf-fb's value. */
export interface PdfArmTable {
  readonly view: PdfViewSwitches["view"];
  readonly images: PdfViewSwitches["images"];
  readonly targets: PdfArmSwitches["targets"];
  readonly finishWithWrites: boolean;
  readonly batchSentence: boolean;
}
/** pdf-fb's: what every caller that names no arm gets. */
export const CONTROL_PDF_TABLE: PdfArmTable = {
  view: "fb",
  images: "on_request",
  targets: "anchor",
  finishWithWrites: false,
  batchSentence: false,
};
const KEYS = Object.keys(CONTROL_PDF_TABLE) as (keyof PdfArmTable)[];

/** An unknown key is refused, and so is a table that differs from pdf-fb in more than one key. */
export const PdfArmTableSchema: Schema<PdfArmTable> = z
  .strictObject({
    view: z.enum(["fb", "plain"]).default(CONTROL_PDF_TABLE.view),
    images: z.enum(["on_request", "with_form"]).default(CONTROL_PDF_TABLE.images),
    targets: z.enum(["anchor", "anchor_or_label"]).default(CONTROL_PDF_TABLE.targets),
    finishWithWrites: z.boolean().default(CONTROL_PDF_TABLE.finishWithWrites),
    batchSentence: z.boolean().default(CONTROL_PDF_TABLE.batchSentence),
  })
  .refine((t) => KEYS.filter((k) => t[k] !== CONTROL_PDF_TABLE[k]).length <= 1, {
    message: `at most one of ${KEYS.join(", ")} differs from pdf-fb`,
  });

export function pdfSwitchesOf(t: PdfArmTable): {
  readonly view: PdfViewSwitches;
  readonly arm: PdfArmSwitches;
} {
  return {
    view: { view: t.view, images: t.images },
    arm: {
      targets: t.targets,
      finishWithWrites: t.finishWithWrites,
      batchSentence: t.batchSentence,
    },
  };
}

/** pdf-fb's switches, which DocPolicy.pdfView and pdfArm give when no arm is set. */
export const CONTROL_PDF_VIEW: PdfViewSwitches = pdfSwitchesOf(CONTROL_PDF_TABLE).view;
export const CONTROL_PDF_ARM: PdfArmSwitches = pdfSwitchesOf(CONTROL_PDF_TABLE).arm;

/** The sets of formats a session that holds a PDF may hold: the PDF alone, or beside one other format. */
export type PdfFormatSet = "pdf" | "docx+pdf" | "xlsx+pdf" | "pptx+pdf";
export const PDF_FORMAT_SETS: readonly PdfFormatSet[] = ["pdf", "docx+pdf", "xlsx+pdf", "pptx+pdf"];
/** The table of a session that holds a PDF. */
export interface PdfSurface {
  readonly manifests: readonly ToolManifest[];
  /** Always empty: the engine's table carries no text. */
  readonly instructions: string;
}

type PdfSetFormat = "docx" | "xlsx" | "pptx" | "pdf";
const formatsOf = (set: PdfFormatSet): readonly PdfSetFormat[] => set.split("+") as PdfSetFormat[];

/** The other format's tools, without doc.finish, which this set's replaces. */
function othersOf(set: PdfFormatSet): readonly ToolManifest[] {
  if (set === "docx+pdf") return DOC_TOOLS.filter((m) => m.name !== "doc.finish");
  if (set === "xlsx+pdf") return [...SHEET_TOOLS, PDF_REVERT, PDF_CHECK];
  if (set === "pptx+pdf") return [...DECK_TOOLS, ...DECK_SHARED, PDF_REVERT, PDF_CHECK];
  return [PDF_REVERT, PDF_CHECK];
}

/**
 * A PDF-only session serves pdf.read, pdf.find, pdf.render, pdf.fill, pdf.annotate, doc.revert, doc.check and
 * doc.finish. A Word file adds the Word tools; a workbook or a deck adds its own. `all` serves the nine.
 */
export function pdfSurfaceFor(
  set: PdfFormatSet,
  _view: PdfViewSwitches,
  _arm: PdfArmSwitches,
  all: boolean = false,
): PdfSurface {
  const pdfTools = all ? PDF_TOOLS : PDF_SERVED;
  const others = othersOf(set);
  const word = set === "docx+pdf";
  // A shared tool serves every held format's output, since the host checks each output against it.
  const formats = formatsOf(set);
  const listed = word ? [...others, ...pdfTools, PDF_FINISH] : [...pdfTools, ...others, PDF_FINISH];
  return { manifests: listed.map((m) => heldOutputs(m, formats)), instructions: "" };
}
