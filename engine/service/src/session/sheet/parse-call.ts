// A workbook call as the core holds it: its ops in draft `base`, what each was sent as, its wire input, and what it
// targets. The arm decides what the wire may hold (wire.ts); the base rule maps it after this (resolve-call.ts).
import type {
  Parsed,
  RevertInput,
  SheetChartInput,
  SheetDeleteInput,
  SheetFillInput,
  SheetFormatInput,
  SheetInsertInput,
  SheetSetInput,
  SheetTabsInput,
} from "@agentic-office/contracts";
import type { DraftRev, OpId } from "@agentic-office/types";
import { fillOp, formatOp, setOp, type OpsParsed } from "./parse.ts";
import { chartsOp } from "./parse-chart.ts";
import { deleteOp, insertOp, tabsOp } from "./parse-lines.ts";
import { landedOf } from "./targets.ts";
import type { SheetCall, SheetTool, SheetView } from "./types.ts";

type Input = Readonly<Record<string, unknown>>;

function opsOf(tool: string, input: Input, view: SheetView): OpsParsed {
  switch (tool) {
    case "sheet.set":
      return setOp(view, input as unknown as SheetSetInput, hasLabels(input));
    case "sheet.fill":
      return fillOp(view, input as unknown as SheetFillInput);
    case "sheet.format":
      return formatOp(view, input as unknown as SheetFormatInput);
    case "sheet.insert":
      return insertOp(view, input as unknown as SheetInsertInput);
    case "sheet.delete":
      return deleteOp(view, input as unknown as SheetDeleteInput);
    case "sheet.tabs":
      return tabsOp(view, input as unknown as SheetTabsInput);
    case "sheet.chart":
      return chartsOp(view, input as unknown as SheetChartInput);
    default:
      throw new TypeError(`${tool} is not a workbook write tool`);
  }
}

/** wb-label's items name cells by row and column: the schema served let them through only under that arm. */
function hasLabels(input: Input): boolean {
  const cells = Array.isArray(input["cells"]) ? (input["cells"] as Input[]) : [];
  return cells.some((c) => c["row"] !== undefined || c["column"] !== undefined);
}

export function parseSheetCall(
  tool: string,
  input: Input,
  view: SheetView,
): Parsed<SheetCall, "xlsx"> {
  if (tool === "doc.revert") {
    const r = input as unknown as RevertInput;
    const call: SheetCall = {
      tool: "doc.revert",
      batch: { base: r.base as DraftRev, ops: [] },
      sent: [],
      revert: r.ops.map((n) => n as OpId),
      input,
      landed: r.ops.map((n) => `op:${n}`),
    };
    return { ok: true, batch: call, notes: [] };
  }
  const p = opsOf(tool, input, view);
  if (!p.ok) return p;
  const note = typeof input["note"] === "string" ? { note: input["note"] } : {};
  const call: SheetCall = {
    tool: tool as SheetTool,
    batch: { base: Number(input["base"]) as DraftRev, ops: p.ops, ...note },
    sent: p.sent,
    revert: null,
    input,
    landed: [],
  };
  return { ok: true, batch: { ...call, landed: landedOf(view, call) }, notes: p.notes };
}
