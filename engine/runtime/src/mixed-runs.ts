// The tools of a session that holds several formats: one kernel, so one turn, one ledger and one claim. A tool goes to
// the doors of the file it names, among the formats whose handlers serve it; a file of a format the tool does not take
// is refused with invalid_input naming what it takes, never run on another format's core. doc.outline of a deck or a
// workbook is that file's map, and doc.finish is the session's.
import { renderFinishResult } from "@agentic-office/contracts/results";
import type { HeldFormat, MixedSession } from "@agentic-office/service";
import type { Refused } from "@agentic-office/contracts";
import type { ToolCallContext, ToolHandler, ToolName, ToolResult } from "@agentic-office/tools";
import { DECK_RUNS, outlineAsRead } from "./deck-runs.ts";
import { PDF_RUNS, pdfOutlineAsRead } from "./pdf-runs.ts";
import { SHEET_RUNS } from "./sheet-runs.ts";

/** About the most one result holds. */
const BUDGET = 16_000;

type Runner = (input: unknown, ctx: ToolCallContext) => Promise<ToolResult<unknown>>;
/** A tool's handler on one held format's doors of the call's session; undefined when that format does not serve it. */
export type RunOf = (format: HeldFormat, name: string, m: MixedSession) => Runner | undefined;

/** The workbook's, the deck's and the PDF's handlers on their doors; Word's come from the caller. */
export function formatRun(
  format: "xlsx" | "pptx" | "pdf",
  name: string,
  m: MixedSession,
): Runner | undefined {
  if (format === "pdf") {
    const run = PDF_RUNS[name];
    const doors = m.pdf;
    return run === undefined || doors === null ? undefined : (input, ctx) => run(doors, input, ctx);
  }
  if (format === "xlsx") {
    const run = SHEET_RUNS[name];
    const doors = m.sheet;
    return run === undefined || doors === null ? undefined : (input, ctx) => run(doors, input, ctx);
  }
  const run = DECK_RUNS[name];
  const doors = m.deck;
  return run === undefined || doors === null ? undefined : (input, ctx) => run(doors, input, ctx);
}

/** doc.outline of a deck or a workbook: the file's map, as deck.read and sheet.read print it. */
function outlineOf(format: HeldFormat, input: unknown, m: MixedSession): Runner | undefined {
  const doc = typeof input === "object" && input !== null && "doc" in input ? input.doc : undefined;
  if (format === "pptx") {
    const read = formatRun("pptx", "deck.read", m);
    return read === undefined ? undefined : (_i, ctx) => read(outlineAsRead(input), ctx);
  }
  if (format === "pdf") {
    const read = formatRun("pdf", "pdf.read", m);
    return read === undefined ? undefined : (_i, ctx) => read(pdfOutlineAsRead(input), ctx);
  }
  const read = format === "xlsx" ? formatRun("xlsx", "sheet.read", m) : undefined;
  return read === undefined ? undefined : (_i, ctx) => read({ doc }, ctx);
}

export function mixedHandler(
  name: ToolName,
  open: (ctx: ToolCallContext) => MixedSession,
  runOf: RunOf,
  refused: (r: Refused, ctx: ToolCallContext) => ToolResult<unknown>,
): ToolHandler<unknown, unknown> {
  return async (input, ctx) => {
    const m = open(ctx);
    if (name === "doc.finish") {
      const { result: out, fix } = await m.finish(input, ctx.call);
      const text = renderFinishResult(out, BUDGET, ctx.render, { formats: m.formats, fix });
      return { output: out, text, exit: out.accepted ? 0 : 3 };
    }
    const takes = m.formats.filter((f) => runOf(f, name, m) !== undefined);
    // doc.create makes a file: it names none, and the first format that makes one does.
    const named = name === "doc.create" ? null : await m.formatOf(input);
    const format = named ?? takes[0] ?? m.formats[0] ?? "docx";
    const run = takes.some((f) => f === format)
      ? runOf(format, name, m)
      : name === "doc.outline" && format !== "docx"
        ? outlineOf(format, input, m)
        : undefined;
    if (run !== undefined) return run(input, ctx);
    return refused(await m.wrongFormat(name, input, ctx.call, takes, format), ctx);
  };
}
