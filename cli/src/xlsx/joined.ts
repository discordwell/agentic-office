// The rows a save typed with their numbers right under a list's last row, made rows of the list (ao/xlsx/joins.ts) once
// every line is written: the tables, names, totals, rules and charts that end with the list take them, and its formula
// columns go on into the cells the rows leave empty.
import { formatCalls, nowNamed, rowsJoining, type Joining } from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { DraftRev, FileId, SheetOp } from "@agentic-office/types";
import type { SheetTurn } from "./engine.ts";
import { ALWAYS, type Sent } from "./send.ts";
import { sendWhole } from "./whole.ts";

const opsOf = ({ sheet, list, headed, count, keep, fills }: Joining): SheetOp[] => [
  ...(fills.length === 0
    ? []
    : [
        {
          op: "fill" as const,
          fills: fills.map((f) => ({ range: { sheet: sheet.key, ...f.area }, formula: `=${f.formula}` })),
        },
      ]),
  {
    op: "join_rows" as const,
    sheet: sheet.key,
    list: { sheet: sheet.key, ...list },
    headed,
    count,
    ...(keep.length === 0 ? {} : { keep }),
  },
];

/** `sent` with its refused table lines sent again: one that asks for the rows its table took asks for nothing now. */
async function tablesAgain(t: SheetTurn, file: FileId, before: WorkbookModel, sent: Sent, draft: number): Promise<Sent> {
  const asks = new Map(
    sent.refused.flatMap(({ edit: e }) => (e.kind === "look" && e.target.table !== undefined ? [[e, e.sheet] as const] : [])),
  );
  if (asks.size === 0) return sent;
  const calls = [...new Set(asks.values())].flatMap((sheet) =>
    formatCalls(before, sheet, [...asks].flatMap(([e, on]) => (on === sheet ? [e] : []))),
  );
  const more = (await sendWhole(t, file, draft, calls, ALWAYS)).sent;
  return {
    applied: [...sent.applied, ...more.applied],
    refused: [...sent.refused.filter((r) => r.edit.kind !== "look" || !asks.has(r.edit)), ...more.refused],
    said: [...sent.said, ...more.said],
    same: [...sent.same, ...more.same],
  };
}

/** What `sent` left, with the rows that belong to a list made its rows, and what the receipt says of those that do not. */
export async function sendJoined(
  t: SheetTurn,
  file: FileId,
  before: WorkbookModel,
  sent: Sent,
): Promise<Sent> {
  const draft = sent.applied.at(-1)?.result.draft.after;
  const now = draft === undefined ? null : await t.s.bookNow(file);
  if (draft === undefined || now === null) return sent;
  const edits = sent.applied.flatMap((a) => a.edits);
  const { joins, said } = rowsJoining(before, now, edits, nowNamed(before, now));
  if (joins.length === 0) return { ...sent, said: [...sent.said, ...said] };
  const words: string[] = [];
  const applied = [...sent.applied];
  let base = draft;
  // All of them go in one pass over the book; where that is refused, each on its own.
  const queue: (readonly Joining[])[] = [joins];
  for (let now = queue.shift(); now !== undefined; now = queue.shift()) {
    const { result } = await t.s.apply(file, { base: base as DraftRev, ops: now.flatMap(opsOf) }, t.call());
    if (result.outcome === "applied") {
      base = result.draft.after;
      // Its calls are no line's: they change neither the lines counted nor the cells named as unlike their column.
      applied.push({ edits: [], result: { ...result, departures: { added: [], fixed: [] } } });
      words.push(...now.flatMap((j) => j.inside));
    } else if (now.length > 1) queue.push(...now.map((j) => [j]));
    else if (result.reason.code !== "no_change") words.push(...now.flatMap((j) => j.outside));
  }
  const joined = { ...sent, applied, said: [...sent.said, ...words, ...said] };
  return base === draft ? joined : tablesAgain(t, file, before, joined, base);
}
