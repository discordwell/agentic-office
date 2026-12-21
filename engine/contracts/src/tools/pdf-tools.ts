// The six PDF tools as the engine's table holds them, and the PDF forms of the shared doc.revert, doc.check and
// doc.finish. A session holds them only when a PDF is attached.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import {
  PdfFindOutputSchema,
  PdfProjectionSchema,
  PdfRenderOutputSchema,
} from "../pdf/projection.ts";
import { PdfWriteResultSchema } from "../pdf/receipt.ts";
import { PdfCheckReportSchema } from "../pdf/report.ts";
import { RefusedSchema } from "../receipt.ts";
import { docCheck } from "./check.ts";
import { docFinish } from "./finish.ts";
import { docRevert } from "./revert.ts";
import {
  PdfAnnotateInputSchema,
  PdfFillInputSchema,
  PdfFindInputSchema,
  PdfPagesInputSchema,
  PdfReadInputSchema,
  PdfRenderInputSchema,
} from "./pdf-inputs.ts";
import { engineTool } from "./common.ts";

type PdfToolName = `pdf.${string}`;

const pdfTool = <I, O>(
  name: PdfToolName,
  input: Schema<I>,
  output: Schema<O>,
  risk: "read" | "write",
): ToolManifest<I, O> =>
  engineTool<I, O>({ name, input, output, risk, returnsFacts: risk === "read" });

const write = PdfWriteResultSchema;
export const pdfRead: ToolManifest = pdfTool(
  "pdf.read",
  PdfReadInputSchema,
  z.union([PdfProjectionSchema, RefusedSchema]),
  "read",
);
export const pdfFind: ToolManifest = pdfTool(
  "pdf.find",
  PdfFindInputSchema,
  z.union([PdfFindOutputSchema, RefusedSchema]),
  "read",
);
export const pdfRender: ToolManifest = pdfTool(
  "pdf.render",
  PdfRenderInputSchema,
  z.union([PdfRenderOutputSchema, RefusedSchema]),
  "read",
);
export const pdfFill: ToolManifest = pdfTool("pdf.fill", PdfFillInputSchema, write, "write");
export const pdfAnnotate: ToolManifest = pdfTool(
  "pdf.annotate",
  PdfAnnotateInputSchema,
  write,
  "write",
);
export const pdfPages: ToolManifest = pdfTool("pdf.pages", PdfPagesInputSchema, write, "write");

/** In this fixed order. */
export const PDF_TOOLS: readonly ToolManifest[] = [
  pdfRead,
  pdfFind,
  pdfRender,
  pdfFill,
  pdfAnnotate,
  pdfPages,
];

/** doc.revert and doc.check in a session that holds a PDF and no Word file, with the outputs a PDF returns. */
export const PDF_REVERT: ToolManifest = { ...docRevert, output: write };
export const PDF_CHECK: ToolManifest = {
  ...docCheck,
  output: z.union([PdfCheckReportSchema, RefusedSchema]),
};
export const PDF_FINISH: ToolManifest = docFinish;
