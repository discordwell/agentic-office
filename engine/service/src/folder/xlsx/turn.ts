// A turn of the workbook session as a save's writes see it: a command's over the file on disk, a call's over bytes in
// memory. A turn that could not write a line of a sheet it takes rows out of, refused or cut by the limit, is dropped
// with nothing written, and another sends the edits without that sheet's (whole-sheet.ts).
import type { CallId, FileId } from "@agentic-office/types";
import type { ReadContext } from "../../core/regions/index.ts";
import type { Problem, SheetEdit } from "../../ao/xlsx/index.ts";
import type { SheetSession } from "../../session/sheet/index.ts";
import { sendAgain } from "./again.ts";
import { cutEdits, NONE_CUT, type Cut } from "./cut-edits.ts";
import { sendJoined } from "./joined.ts";
import type { WorkbookLayout } from "./layout.ts";
import { callsOf, type Sent } from "./send.ts";
import { sendSetIn } from "./set-in.ts";
import type { Now } from "./sheet-files.ts";
import { heldBack, type Held } from "./whole-sheet.ts";
import { sendWithin } from "./within.ts";

/** The time a save has. */
export interface Limit {
  readonly seconds: number;
  /** Whole milliseconds left, never below 0. */
  left(): number;
}

/** The workbook session a save writes through. */
export interface SheetTurn {
  readonly s: SheetSession;
  readonly file: FileId;
  readonly render: ReadContext["render"];
  /** A new call's id in this turn. */
  call(): CallId;
}

/** The file as a turn finds it or leaves it. */
export interface Laid {
  readonly layout: WorkbookLayout;
}

export interface OpenTurn<L extends Laid> extends SheetTurn {
  /** Ends the turn, which writes the file; the file as it is then. */
  close(written: readonly SheetEdit[]): Promise<L>;
  /** Lets go of what the turn held, closed or dropped. */
  end(): Promise<void>;
}

/** What a save's turns run on. */
export interface Turn<L extends Laid> {
  /** The file as the turn finds it. */
  readonly now: L;
  /** The folder's files as they are to be. */
  readonly wrote: Now;
  readonly limit: Limit;
  /** What the layout of the file took, in milliseconds. */
  readonly layoutMs: number;
  /** Only what the edits ask is written, and what they make untrue: no look, width or indent of ao's own beside them. */
  readonly onlyAsked?: boolean;
  /** Opens the session over the file as `now` has it. */
  open(now: L): Promise<OpenTurn<L>>;
}

export interface Turned<L extends Laid> {
  readonly sent: Sent;
  /** The sheets that wait whole, and those not deleted. */
  readonly waiting: readonly Problem[];
  /** What the time ran out before, of the lines that do not wait with their sheet. */
  readonly cut: Cut;
  readonly after: L;
}

/** A turn's calls; `held`: the edits that are to wait; `after`: null where the turn was dropped for them. */
interface Attempt<L extends Laid> {
  readonly sent: Sent;
  readonly cut: readonly SheetEdit[];
  readonly held: Held;
  readonly after: L | null;
}

/** The edits sent in one turn, and closed, which writes them, unless `heldOf` finds edits that are to wait. */
async function attempt<L extends Laid>(
  turn: Turn<L>,
  edits: readonly SheetEdit[],
  heldOf: (sent: Sent, cut: readonly SheetEdit[]) => Held,
): Promise<Attempt<L>> {
  const { now, limit, layoutMs } = turn;
  const { model } = now.layout;
  const t = await turn.open(now);
  try {
    const first = model.sheets.find((x) => x.kind === "worksheet");
    const read = await t.s.read({ sheet: first?.name ?? "", rows: "1" }, t.call(), t.render);
    if (!("projection" in read)) throw new Error(`the workbook could not be read: ${read.reason.code}`);
    const { draft } = read.projection.header;
    const within = await sendWithin(t, draft, callsOf(model, edits), limit, layoutMs);
    const cut = cutEdits(within.late, edits);
    const late = new Set(cut);
    const inTime = edits.filter((e) => !late.has(e));
    const again = await sendAgain(t, model, inTime, within.sent);
    const held = heldOf(again, cut);
    if (held.edits.size > 0) return { sent: again, cut, held, after: null };
    const joined = await sendJoined(t, model, again);
    const sent = turn.onlyAsked === true ? joined : await sendSetIn(t, model, joined, limit);
    const after = await t.close(sent.applied.flatMap((x) => x.edits));
    return { sent, cut, held, after };
  } finally {
    await t.end();
  }
}

/** The edits written, `problems` the lines of the same save no edit was read from. */
export async function turned<L extends Laid>(
  turn: Turn<L>,
  edits: readonly SheetEdit[],
  problems: readonly Problem[] = [],
): Promise<Turned<L>> {
  const refused: Sent["refused"][number][] = [];
  const waiting: Problem[] = [];
  let left = edits;
  // Each round holds back a sheet or a deletion more, so the rounds end with the edits.
  for (;;) {
    const a = await attempt(turn, left, (sent, cut) =>
      heldBack(turn.now.layout, turn.wrote, left, { problems, refused: sent.refused, cut }),
    );
    if (a.after !== null)
      return {
        sent: { ...a.sent, refused: [...refused, ...a.sent.refused] },
        waiting,
        cut: { edits: a.cut, seconds: turn.limit.seconds },
        after: a.after,
      };
    const waits = (e: SheetEdit): boolean =>
      a.held.edits.has(e) || (e.kind === "set" && e.of !== undefined && a.held.edits.has(e.of));
    refused.push(...a.sent.refused.filter((r) => waits(r.edit)));
    waiting.push(...a.held.problems);
    left = left.filter((e) => !a.held.edits.has(e));
    if (left.length === 0)
      return { sent: { applied: [], refused, said: [], same: [] }, waiting, cut: NONE_CUT, after: turn.now };
  }
}
