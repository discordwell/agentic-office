// The workbook tools' handlers: each binds a manifest to the workbook doors of its call's turn and renders the
// session's output with the one renderer for it. Exit 0 for applied or a read, 3 for refused.
import type {
  Refused,
  SheetArmSwitches,
  SheetFormatSet,
  SheetViewSwitches,
} from "@agentic-office/contracts";
import {
  renderFinishResult,
  renderSheetCheckReport,
  renderSheetCreated,
  renderSheetRefusal,
  renderSheetWriteResult,
} from "@agentic-office/contracts/results";
import type { SheetSession, SheetTool } from "@agentic-office/service";
import { renderedResult } from "./render-runs.ts";
import type { ToolCallContext, ToolResult } from "@agentic-office/tools";

/** About the most one result holds. */
const BUDGET = 16_000;

export type SheetRun = (
  s: SheetSession,
  input: unknown,
  ctx: ToolCallContext,
) => Promise<ToolResult<unknown>>;

const isRefused = (x: object): x is Refused => "outcome" in x && x.outcome === "refused";
const result = (output: unknown, text: string, exit: 0 | 3): ToolResult<unknown> => ({
  output,
  text,
  exit,
});

const sheetWriter =
  (tool: SheetTool): SheetRun =>
  async (s, input, ctx) => {
    const out = await s.write(tool, input, ctx.call);
    return result(
      out,
      renderSheetWriteResult(out, tool, BUDGET, ctx.render),
      isRefused(out) ? 3 : 0,
    );
  };

export const SHEET_RUNS: Readonly<Record<string, SheetRun>> = {
  "sheet.read": async (s, input, ctx) => {
    const out = await s.read(input, ctx.call, ctx.render);
    return isRefused(out)
      ? result(out, renderSheetRefusal(out, "sheet.read", BUDGET, ctx.render), 3)
      : result(out.projection, out.text, 0);
  },
  "sheet.find": async (s, input, ctx) => {
    const out = await s.find(input, ctx.call, ctx.render);
    return isRefused(out)
      ? result(out, renderSheetRefusal(out, "sheet.find", BUDGET, ctx.render), 3)
      : result(out.output, out.text, 0);
  },
  "sheet.set": sheetWriter("sheet.set"),
  "sheet.fill": sheetWriter("sheet.fill"),
  "sheet.insert": sheetWriter("sheet.insert"),
  "sheet.delete": sheetWriter("sheet.delete"),
  "sheet.format": sheetWriter("sheet.format"),
  "sheet.tabs": sheetWriter("sheet.tabs"),
  "sheet.chart": sheetWriter("sheet.chart"),
  "doc.revert": sheetWriter("doc.revert"),
  "doc.check": async (s, input, ctx) => {
    const out = await s.check(input, ctx.call);
    return isRefused(out)
      ? result(out, renderSheetRefusal(out, "doc.check", BUDGET, ctx.render), 3)
      : result(out, renderSheetCheckReport(out, BUDGET, ctx.render), 0);
  },
  "doc.finish": async (s, input, ctx) => {
    const { result: out, fix } = await s.finish(input, ctx.call);
    const text = renderFinishResult(out, BUDGET, ctx.render, { sheet: true, fix });
    return result(out, text, out.accepted ? 0 : 3);
  },
  "doc.render": async (s, input, ctx) => {
    const out = await s.docRender(input, ctx.call, { images: ctx.images === true });
    return isRefused(out)
      ? result(out, renderSheetRefusal(out, "doc.render", BUDGET, ctx.render), 3)
      : renderedResult(out, ctx.render);
  },
  "doc.create": async (s, input, ctx) => {
    const out = await s.create(input, ctx.call);
    return isRefused(out)
      ? result(out, renderSheetRefusal(out, "doc.create", BUDGET, ctx.render), 3)
      : result(out, renderSheetCreated(out, ctx.render), 0);
  },
};

/** The workbook switches a host serves, and the formats its sessions hold: a Word file beside. */
export interface SheetHost {
  readonly view: SheetViewSwitches;
  readonly arm: SheetArmSwitches;
  /** "xlsx" when absent. */
  readonly set?: SheetFormatSet;
}
