// A save's batches under the call's limit (whole.ts). The first pass over the book always goes; a later one goes only
// while the time left holds it, the turn's close (about a pass's work again) and the layout of the saved file (up to
// twice the layout before). The lines of the calls not sent are not written: they stay in the folder as the agent
// wrote them, and the receipt says a save again writes them.
import { batchesOf, type Call, type Problem } from "@agentic-office/service/ao/xlsx";
import type { DraftRev, FileId, SheetKey } from "@agentic-office/types";
import type { Limit } from "../limit.ts";
import type { SheetTurn } from "./engine.ts";
import type { Sent } from "./send.ts";
import { sendWhole, type Pace } from "./whole.ts";

export interface SentWithin {
  readonly sent: Sent;
  /** A line for each line of the folder whose edits no call sent. */
  readonly unsent: readonly Problem[];
}

/**
 * A pass is taken as long as the longest so far, and at least twice the layout before: one the core refused early
 * stopped short of its retry, which reads and writes the whole book.
 */
function paceOf(limit: Limit, layoutMs: number): Pace {
  let longest = 0;
  let passes = 0;
  return {
    go: () => passes === 0 || limit.left() > 2 * Math.max(longest, 2 * layoutMs) + 2 * layoutMs,
    async time(work) {
      const started = performance.now();
      try {
        return await work();
      } finally {
        longest = Math.max(longest, performance.now() - started);
        passes++;
      }
    },
  };
}

/** A call's items with the ops its sheet's key makes. */
export const withKey = (call: Call, key: SheetKey): Call => ({
  ...call,
  items: call.items.map((i) => (i.keyed === undefined ? i : { ...i, op: i.keyed(key) })),
});

/**
 * A call's ops made by its sheet's key as the batches before leave the book, the sheets the save adds made; its lines
 * refused when the book holds no sheet of its name, as when the save could not add it.
 */
async function keyed(
  t: SheetTurn,
  file: FileId,
  base: number,
  call: Call,
  refused: Sent["refused"][number][],
): Promise<Call[]> {
  const sheet = call.sheet;
  if (sheet === null || call.items.every((i) => i.keyed === undefined)) return [call];
  const key = await t.s.sheetKey(file, sheet, base as DraftRev);
  if (key === null) {
    const reason = { code: "sheet_not_found" as const, sheet, candidates: [] };
    refused.push(...call.items.map((i) => ({ edit: i.edit, reason })));
    return [];
  }
  return [withKey(call, key)];
}

export async function sendWithin(
  t: SheetTurn,
  file: FileId,
  base: number,
  calls: readonly Call[],
  limit: Limit,
  layoutMs: number,
): Promise<SentWithin> {
  const pace = paceOf(limit, layoutMs);
  const applied: Sent["applied"][number][] = [];
  const refused: Sent["refused"][number][] = [];
  const same: Sent["same"][number][] = [];
  const late: Call[] = [];
  for (const batch of batchesOf(calls)) {
    const ready: Call[] = [];
    for (const c of batch) ready.push(...(await keyed(t, file, base, c, refused)));
    const r = await sendWhole(t, file, base, ready, pace);
    applied.push(...r.sent.applied);
    refused.push(...r.sent.refused);
    same.push(...r.sent.same);
    late.push(...r.late);
  }
  const why = `not written, since ao answers within ${limit.seconds} s and its time ran out first: the line stays in the folder, and a save again writes it`;
  const unsent = new Map<string, Problem>();
  for (const call of late)
    for (const { edit } of call.items)
      for (const line of edit.from.lines.length === 0 ? [null] : edit.from.lines)
        unsent.set(`${edit.from.file}:${line}`, {
          file: edit.from.file,
          line,
          text: edit.from.after,
          why,
        });
  return { sent: { applied, refused, said: [], same }, unsent: [...unsent.values()] };
}
