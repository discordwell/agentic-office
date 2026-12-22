// A save's edits written in one turn of the workbook session, the file laid out as the turn left it. A turn that could
// not write a line of a sheet it takes rows out of, refused or cut by the limit, is dropped with nothing on disk, and
// another sends the edits without that sheet's (whole-sheet.ts).
import type { Problem, SheetEdit } from "@agentic-office/service/ao/xlsx";
import { readUndos, writeUndos, type HostRecord, type Paths } from "@agentic-office/host/state";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { sendAgain } from "./again.ts";
import { cutEdits, NONE_CUT, type Cut } from "./cut-lines.ts";
import { openSheetTurn } from "./engine.ts";
import { laidOutNow, type XlsxBase } from "./folder.ts";
import { sendJoined } from "./joined.ts";
import type { WorkbookLayout } from "./layout.ts";
import { rulesSaid } from "./rules-said.ts";
import { callsOf, type Sent } from "./send.ts";
import { sendSetIn } from "./set-in.ts";
import { heldBack, type Held } from "./whole-sheet.ts";
import { sendWithin } from "./within.ts";

/** What a save's turn of the engine runs on. */
export interface Turn {
  readonly p: Paths;
  readonly h: HostRecord;
  readonly base: XlsxBase;
  readonly now: WorkbookLayout;
  /** A file of the folder as the agent left it, null for none. */
  readonly wrote: (path: string) => string | null;
  readonly env: NodeJS.ProcessEnv;
  readonly limit: Limit;
  readonly layoutMs: number;
}

/** The file as a turn left it. */
interface After {
  readonly version: XlsxBase["version"];
  readonly layout: WorkbookLayout;
}

export interface Turned {
  readonly sent: Sent;
  /** The sheets that wait whole, and those not deleted. */
  readonly waiting: readonly Problem[];
  /** What the time ran out before, of the lines that do not wait with their sheet. */
  readonly cut: Cut;
  readonly after: After;
  /** What each colour rule the save made does in the saved file (rules-made.ts). */
  readonly rules: readonly string[];
}

/** A turn's calls; `held`: the edits that are to wait; `after`: null where the turn was dropped for them. */
interface Attempt {
  readonly sent: Sent;
  readonly cut: readonly SheetEdit[];
  readonly held: Held;
  readonly after: After | null;
  readonly rules: readonly string[];
}

/** The edits sent in one turn, and closed, which writes them, unless `heldOf` finds edits that are to wait. */
async function attempt(
  { p, h, base, now, env, limit, layoutMs }: Turn,
  edits: readonly SheetEdit[],
  heldOf: (sent: Sent, cut: readonly SheetEdit[]) => Held,
): Promise<Attempt> {
  const ports = aoPorts(env, null, limit);
  try {
    const t = openSheetTurn(p, h, ports, limit);
    const first = now.model.sheets.find((x) => x.kind === "worksheet");
    const read = await t.s.read({ sheet: first?.name ?? "", rows: "1" }, t.call(), t.render);
    if (!("projection" in read))
      throw new Error(`the save could not read ${p.name}: ${read.reason.code}`);
    const calls = callsOf(now.model, edits);
    const draft = read.projection.header.draft;
    const within = await sendWithin(t, h.file, draft, calls, limit, layoutMs);
    const cut = cutEdits(within.late, edits);
    const late = new Set(cut);
    const inTime = edits.filter((e) => !late.has(e));
    const again = await sendAgain(t, h.file, now.model, inTime, within.sent);
    const held = heldOf(again, cut);
    if (held.edits.size > 0) return { sent: again, cut, held, after: null, rules: [] };
    const joined = await sendJoined(t, h.file, now.model, again);
    const sent = await sendSetIn(t, h.file, now.model, joined, limit);
    // The close keeps the version the folder was laid out from, which ao undo puts back.
    await t.close([base.version]);
    // The undo record goes with the write, before the read back.
    const wrote = t.door.onDisk().version;
    if (wrote !== base.version)
      writeUndos(p, [...readUndos(p), { before: base.version, after: wrote }]);
    const after = laidOutNow(p, h);
    if (typeof after === "string")
      throw new Error(`the save wrote ${p.name} so it reads no more: ${after}`);
    const written = sent.applied.flatMap((x) => x.edits);
    const rules = await rulesSaid(p.file, now.model, written, ports.of("xlsx").calculator, limit);
    return { sent, cut, held, after, rules };
  } finally {
    await ports.close();
  }
}

/** The edits written, `problems` the lines of the same save no edit was read from. */
export async function turned(
  turn: Turn,
  edits: readonly SheetEdit[],
  problems: readonly Problem[] = [],
): Promise<Turned> {
  const refused: Sent["refused"][number][] = [];
  const waiting: Problem[] = [];
  let left = edits;
  // Each round holds back a sheet or a deletion more, so the rounds end with the edits.
  for (let k = 0; ; k++) {
    const h = { ...turn.h, turns: turn.h.turns + k };
    const a = await attempt({ ...turn, h }, left, (sent, cut) =>
      heldBack(turn.now, turn.wrote, left, { problems, refused: sent.refused, cut }),
    );
    if (a.after !== null)
      return {
        sent: { ...a.sent, refused: [...refused, ...a.sent.refused] },
        waiting,
        cut: { edits: a.cut, seconds: turn.limit.seconds },
        after: a.after,
        rules: a.rules,
      };
    const waits = (e: SheetEdit): boolean =>
      a.held.edits.has(e) || (e.kind === "set" && e.of !== undefined && a.held.edits.has(e.of));
    refused.push(...a.sent.refused.filter((r) => waits(r.edit)));
    waiting.push(...a.held.problems);
    left = left.filter((e) => !a.held.edits.has(e));
    if (left.length === 0)
      return {
        sent: { applied: [], refused, said: [], same: [] },
        waiting,
        cut: NONE_CUT,
        after: { version: turn.base.version, layout: turn.now },
        rules: [],
      };
  }
}
