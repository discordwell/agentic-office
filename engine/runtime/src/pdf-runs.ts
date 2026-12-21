// The PDF tools' handlers: each binds a manifest to the PDF doors of its call's turn and renders the session's
// output with the one renderer for it, under the view switches of the file the call names, so plain reads no label
// in any result. In a session of several formats, mixed-runs.ts sends each call to the doors of the file it names.
// Exit 0 for applied or a read, 3 for refused.
import {
  renderPdfCheckReport,
  type PdfArmSwitches,
  type PdfFormatSet,
  type PdfViewSwitches,
  type Refused,
} from "@agentic-office/contracts";
import { renderPdfRender } from "@agentic-office/contracts/pdf-view";
import {
  renderFinishResult,
  renderRefusal,
  renderWriteResult,
} from "@agentic-office/contracts/results";
import type { PdfSession, PdfTool } from "@agentic-office/service";
import type { ToolCallContext, ToolName, ToolResult } from "@agentic-office/tools";

/** About the most one result holds. */
const BUDGET = 16_000;

export type PdfRun = (
  s: PdfSession,
  input: unknown,
  ctx: ToolCallContext,
) => Promise<ToolResult<unknown>>;

const isRefused = (x: object): x is Refused => "outcome" in x && x.outcome === "refused";
const result = (output: unknown, text: string, exit: 0 | 3): ToolResult<unknown> => ({
  output,
  text,
  exit,
});

const refusedResult = (r: Refused, tool: ToolName, ctx: ToolCallContext, view: PdfViewSwitches) =>
  result(r, renderRefusal(r, tool, BUDGET, ctx.render, view), 3);

const writer =
  (tool: PdfTool): PdfRun =>
  async (s, input, ctx) => {
    const view = await s.viewOf(input);
    const out = await s.write(tool, input, ctx.call);
    return result(
      out,
      renderWriteResult(out, tool, BUDGET, ctx.render, view),
      isRefused(out) ? 3 : 0,
    );
  };

/**
 * A render as the model reads it. A tool result carries text only on every surface (kernel/tools McpAnswer and the
 * CLI print text), so the drawn page cannot reach the model: the first line says so, and the legend names each mark
 * with its place in points.
 */
function renderedText(
  out: Parameters<typeof renderPdfRender>[0],
  view: PdfViewSwitches,
  ctx: ToolCallContext,
): string {
  const pages = out.pages.map((p) => p.page);
  const first = `RENDERED "${out.doc}" · draft ${out.draft} · ${pages.length === 1 ? "page" : "pages"} ${pages.join(", ")} drawn · no image reaches you in this version: the legend below gives each mark's place`;
  return [first, renderPdfRender(out, view, ctx.render).legend].join("\n");
}

export const PDF_RUNS: Readonly<Record<string, PdfRun>> = {
  "pdf.read": async (s, input, ctx) => {
    const view = await s.viewOf(input);
    const out = await s.read(input, ctx.call, ctx.render);
    return isRefused(out)
      ? refusedResult(out, "pdf.read", ctx, view)
      : result(out.projection, out.text, 0);
  },
  "pdf.find": async (s, input, ctx) => {
    const view = await s.viewOf(input);
    const out = await s.find(input, ctx.call, ctx.render);
    return isRefused(out)
      ? refusedResult(out, "pdf.find", ctx, view)
      : result(out.output, out.text, 0);
  },
  "pdf.render": async (s, input, ctx) => {
    const view = await s.viewOf(input);
    const out = await s.render(input, ctx.call);
    return isRefused(out)
      ? refusedResult(out, "pdf.render", ctx, view)
      : result(out, renderedText(out, view, ctx), 0);
  },
  "pdf.fill": writer("pdf.fill"),
  "pdf.annotate": writer("pdf.annotate"),
  "pdf.pages": writer("pdf.pages"),
  "doc.revert": writer("doc.revert"),
  "doc.check": async (s, input, ctx) => {
    const view = await s.viewOf(input);
    const out = await s.check(input, ctx.call);
    return isRefused(out)
      ? refusedResult(out, "doc.check", ctx, view)
      : result(out, renderPdfCheckReport(out, BUDGET, ctx.render, view), 0);
  },
  "doc.finish": async (s, input, ctx) => {
    const { result: out, fix } = await s.finish(input, ctx.call);
    const text = renderFinishResult(out, BUDGET, ctx.render, { pdf: true, fix });
    return result(out, text, out.accepted ? 0 : 3);
  },
};

/** doc.outline of a PDF: its facts, as pdf.read's `facts` part prints them. */
export const pdfOutlineAsRead = (input: unknown): Readonly<Record<string, unknown>> => {
  const doc =
    typeof input === "object" && input !== null && "doc" in input ? { doc: input.doc } : {};
  return { ...doc, part: "facts" };
};

/** The PDF switches a host serves, and the formats its sessions hold beside the PDF. */
export interface PdfHost {
  readonly view: PdfViewSwitches;
  readonly arm: PdfArmSwitches;
  readonly set: PdfFormatSet;
}
