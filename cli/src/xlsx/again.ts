// A save's writes after its inserts: the formulas it wrote that name the lines it inserted, written again as written,
// and the notes of new rows at their rows, as one more core batch (whole.ts).
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import {
  CELLS,
  chunks,
  item,
  mapped,
  writtenAgain,
  type Call,
  type Item,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import type { FileId } from "@agentic-office/types";
import type { SheetTurn } from "./engine.ts";
import { newRowNote, type Sent } from "./send.ts";
import { ALWAYS, sendWhole } from "./whole.ts";

/**
 * The notes written under `+ |` lines, each at its new row as the save leaves the sheet. A note whose insert
 * was refused is refused for the same reason, so its line stays to fix.
 */
function newRowNotes(
  edits: readonly SheetEdit[],
  sent: Sent,
): Pick<Sent, "refused"> & { calls: Call[] } {
  const applied = sent.applied.flatMap((a) => a.edits);
  const refused: Sent["refused"][number][] = [];
  const bySheet = new Map<string, Item[]>();
  for (const e of edits.filter(newRowNote)) {
    const u = e.under;
    const ofIt = (x: SheetEdit): boolean =>
      x.kind === "insert" && x.sheet === e.sheet && x.axis === "rows" && x.after === u?.after;
    const no = sent.refused.find((r) => ofIt(r.edit));
    if (u === undefined || no !== undefined || !applied.some(ofIt)) {
      if (no !== undefined) refused.push({ edit: e, reason: no.reason });
      continue;
    }
    const lines = applied.filter(
      (x) => (x.kind === "insert" || x.kind === "delete") && x.sheet === e.sheet,
    );
    const at = `${e.at.replace(/\d+$/u, "")}${(mapped(u.after, "rows", lines) ?? u.after) + u.k}`;
    const wire = { at, text: e.text };
    const items = bySheet.get(e.sheet);
    const one = item({ ...e, at }, "notes", wire);
    if (items === undefined) bySheet.set(e.sheet, [one]);
    else items.push(one);
  }
  const calls = [...bySheet].flatMap(([sheet, items]) =>
    chunks("sheet.format", sheet, items, CELLS, 100),
  );
  return { calls, refused };
}

/**
 * After the inserts, the formulas the save wrote that name the lines it inserted, written again as written; their
 * applied calls carry no edit of their own, so the receipt names each written line once, and says why. The notes of
 * new rows go then too, and the receipt names each.
 */
export async function sendAgain(
  t: SheetTurn,
  file: FileId,
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  sent: Sent,
): Promise<Sent> {
  const again = writtenAgain(
    model,
    sent.applied.flatMap((a) => a.edits),
  );
  const notes = newRowNotes(edits, sent);
  const calls = [...again.calls, ...notes.calls];
  const draft = sent.applied.at(-1)?.result.draft.after;
  const was = { ...sent, refused: [...sent.refused, ...notes.refused] };
  if (calls.length === 0 || draft === undefined) return was;
  const more = await sendWhole(t, file, draft, calls, ALWAYS);
  return {
    applied: [
      ...sent.applied,
      ...more.sent.applied.map((a) => ({ edits: a.edits.filter(newRowNote), result: a.result })),
    ],
    refused: [...was.refused, ...more.sent.refused],
    said: [...sent.said, ...again.said],
  };
}
