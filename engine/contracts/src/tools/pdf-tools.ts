// The nine PDF tools as the engine's table holds them, and the PDF forms of the shared doc.revert, doc.check and
// doc.finish. A session holds them only when a PDF is attached. A session serves pdf.read, pdf.find, pdf.render,
// pdf.fill and pdf.annotate's notes; the table holds the other four, and no session serves them.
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
  PdfAssembleInputSchema,
  PdfFillInputSchema,
  PdfFindInputSchema,
  PdfFixInputSchema,
  PdfPagesInputSchema,
  PdfReadInputSchema,
  PdfRedactInputSchema,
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
export const pdfAssemble: ToolManifest = pdfTool(
  "pdf.assemble",
  PdfAssembleInputSchema,
  z.union([PdfProjectionSchema, RefusedSchema]),
  "write",
);
export const pdfRedact: ToolManifest = pdfTool("pdf.redact", PdfRedactInputSchema, write, "write");
export const pdfFix: ToolManifest = pdfTool("pdf.fix", PdfFixInputSchema, write, "write");

/** In this fixed order. */
export const PDF_TOOLS: readonly ToolManifest[] = [
  pdfRead,
  pdfFind,
  pdfRender,
  pdfFill,
  pdfAnnotate,
  pdfPages,
  pdfAssemble,
  pdfRedact,
  pdfFix,
];
/** pdf.read, pdf.find, pdf.render and pdf.fill. */
export const PDF_SLICE_1: readonly ToolManifest[] = PDF_TOOLS.slice(0, 4);
/** What a session serves: those four and pdf.annotate's notes. */
export const PDF_SERVED: readonly ToolManifest[] = [...PDF_SLICE_1, pdfAnnotate];

/** doc.revert and doc.check in a session that holds a PDF and no Word file, with the outputs a PDF returns. */
export const PDF_REVERT: ToolManifest = { ...docRevert, output: write };
export const PDF_CHECK: ToolManifest = {
  ...docCheck,
  output: z.union([PdfCheckReportSchema, RefusedSchema]),
};
export const PDF_FINISH: ToolManifest = docFinish;
