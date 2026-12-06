// A workbook's turn for its folder: the workbook session of the typed tools over the file's door and side store,
// reached by its doors. A save is one turn: every write names cells as the folder laid them out (the turn's first
// draft), the session maps them on through the turn's earlier writes, and the turn's close writes. Each evaluation of
// the workbook may take what is left of the call's limit but what the save keeps for its calls, its close and the
// layout after: every ao command starts its engine cold, and a large workbook takes longer than the typed tools' 3 s a
// batch. What the limit does not leave time for is written with no value (calc-limit.ts).
import type { Limit } from "../limit.ts";
import type { Ports } from "../ports.ts";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { openTypedTurn, typedTools, type TypedTurn } from "../typed.ts";

export type SheetSession = ReturnType<ReturnType<typeof typedTools>["sheetSession"]>;
export type SheetTurn = TypedTurn<SheetSession>;

/** The share of the limit a save keeps after its last evaluation, at least. */
const KEPT_SHARE = 0.25;

/**
 * The milliseconds a save keeps after its last evaluation, for its calls, its close and the layout after: a quarter
 * of the limit, or four times the layout before the save, whichever is more.
 */
const keptMs = (limit: Limit, layoutMs: number): number =>
  Math.max(limit.seconds * 1000 * KEPT_SHARE, 4 * layoutMs);

export function openSheetTurn(
  p: Paths,
  host: HostRecord,
  ports: Ports,
  limit: Limit,
  layoutMs: number,
): SheetTurn {
  const left = (): number => Math.max(0, limit.left() - keptMs(limit, layoutMs));
  // The folder's save widens no text column: its receipt names the cells cut off and the width that shows them. Its
  // calls go as one batch (whole.ts), so the core takes any number of cells and lays a look onto a cell's new value.
  const folder = { calcDeadlineMs: left, widenCutText: false, wholeSave: true };
  return openTypedTurn(p, host, ports, "xlsx", (tools, ...at) => tools.sheetSession(...at), folder);
}
