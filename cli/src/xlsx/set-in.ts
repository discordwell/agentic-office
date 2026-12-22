// The last writes of a save, on the sheets it made: a step of indent on each column of text that begins right where the
// figures left of it end (ao/xlsx/set-in.ts), and the headings over figures set right as the figures are
// (ao/xlsx/headings-right.ts), each with the width that keeps such text whole; and the columns no line gave a width
// made wide enough for a title merged over them (ao/xlsx/cut-merge.ts). They go once every line is written, as
// what a formula shows and which side a look sets a cell to tell where the words begin.
import {
  CELLS,
  chunks,
  headingEdits,
  headingRanges,
  headingsSaid,
  isCopy,
  item,
  leftHeadings,
  mergeWidths,
  setInColumns,
  setInEdits,
  setInRanges,
  setInSaid,
} from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { parseA1, type FileId } from "@agentic-office/types";
import type { Limit } from "../limit.ts";
import type { SheetTurn } from "./engine.ts";
import { ALWAYS, type Sent } from "./send.ts";
import { sendWhole } from "./whole.ts";

/** What `sent` left, with the words of the sheets it made set in and their headings right; as it is where less than half the call's time is left. */
export async function sendSetIn(
  t: SheetTurn,
  file: FileId,
  before: WorkbookModel,
  sent: Sent,
  limit: Limit,
): Promise<Sent> {
  const draft = sent.applied.at(-1)?.result.draft.after;
  const now = draft === undefined || limit.left() < limit.seconds * 500 ? null : await t.s.bookNow(file);
  if (draft === undefined || now === null) return sent;
  const held = new Set(before.sheets.filter((s) => s.cells.count > 0).map((s) => s.key));
  // A copy keeps the looks of the sheet it was made of.
  const copies = new Set(sent.applied.flatMap((a) => a.edits.filter(isCopy).map((e) => e.item.add)));
  const made = now.sheets
    .filter((s) => !held.has(s.key) && !copies.has(s.name))
    .map((s) => {
      const columns = setInColumns(now, s);
      const headings = leftHeadings(now, s, columns);
      const edits = [...headingEdits(s.name, headings), ...setInEdits(s.name, columns)];
      const merged = mergeWidths(now, s, widthsSet(sent, s.name), edits);
      return { sheet: s.name, columns, headings, edits: [...edits, ...merged.edits], merged: merged.said };
    });
  const calls = made.flatMap(({ sheet, edits }) =>
    chunks("sheet.format", sheet, edits.map((e) => item(e, "targets", { ...e.target })), CELLS),
  );
  if (calls.length === 0) return sent;
  const more = (await sendWhole(t, file, draft, calls, ALWAYS)).sent;
  if (more.refused.length > 0) return { ...sent, applied: [...sent.applied, ...unsaid(more)] };
  const right = made.flatMap((s) => headingRanges(s.sheet, s.headings));
  const ranges = made.flatMap((s) => setInRanges(s.sheet, s.columns));
  return {
    ...sent,
    applied: [...sent.applied, ...unsaid(more)],
    said: [
      ...sent.said,
      ...(right.length === 0 ? [] : [headingsSaid(right)]),
      ...(ranges.length === 0 ? [] : [setInSaid(ranges)]),
      ...made.flatMap((s) => s.merged),
    ],
  };
}

/** The columns of a sheet that a line of this save gave a width in characters. */
const widthsSet = (sent: Sent, sheet: string): ReadonlySet<number> =>
  new Set(
    sent.applied.flatMap((a) =>
      a.edits.flatMap((e) => {
        if (e.kind !== "look" || e.sheet !== sheet || typeof e.target.width !== "number") return [];
        const p = parseA1(e.target.range);
        return p.ok ? Array.from({ length: p.range.right - p.range.left + 1 }, (_, k) => p.range.left + k) : [];
      }),
    ),
  );

/** Its calls as no line's: neither changes the receipt counts nor cells it names as unlike their column. */
const unsaid = (sent: Sent): Sent["applied"] =>
  sent.applied.map((a) => ({ edits: [], result: { ...a.result, departures: { added: [], fixed: [] } } }));
