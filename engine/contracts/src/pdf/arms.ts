// The PDF arms: an arm file's [domain.pdf] table and the switches it gives DocPolicy.pdfView and DocPolicy.pdfArm.
// PDF_TABLE is the engine's table.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import { PDF_CHECK, PDF_FINISH, PDF_REVERT, PDF_TOOLS } from "../tools/pdf-tools.ts";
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

/** The engine's table of a PDF session: the PDF tools, doc.revert, doc.check and doc.finish. */
export const PDF_TABLE: readonly ToolManifest[] = [...PDF_TOOLS, PDF_REVERT, PDF_CHECK, PDF_FINISH];
