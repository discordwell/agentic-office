// What a save's lines came to, read from the file after the close. A close that wrote nothing makes every line not
// written, with the check that stopped it; else each line the file does not hold is not written, with what the file
// holds there. A pass that wrote the file and whose every line the file read back does not hold wrote nothing a
// line asked: the file is put back to its bytes before the pass, as ao undo puts it back, the pass's undo record
// goes, and the folder is laid out from the file as it is again. A receipt that says no line was written is so of a
// file as it was.
import type { VersionId } from "@agentic-office/files";
import { DiskVersionDoor } from "@agentic-office/host/door";
import {
  readUndos,
  writeUndos,
  type HostRecord,
  type Paths,
  type Undo,
} from "@agentic-office/host/state";
import type { DeckBase, Layout } from "./folder.ts";
import { unheldOf, type Already, type ReadBack, type Respelled } from "./held.ts";
import { withMadeAnchors } from "./new-piece.ts";
import type { Sent } from "./send.ts";

/**
 * A pass's lines to read back: `before` and `after` the file's versions around the pass's close, `joins` the first
 * pass's undo record when this is the second.
 */
export interface Pass {
  readonly p: Paths;
  readonly host: HostRecord;
  readonly base: DeckBase;
  /** The agent's files as the save read them. */
  readonly mine: ReadonlyMap<string, string>;
  readonly sent: Sent;
  readonly failed: readonly string[];
  readonly before: VersionId;
  readonly after: VersionId;
  readonly joins: Undo | null;
  /** The file laid out as it is on disk now, in a turn of its own that keeps the versions named. */
  readonly layOut: (keep: readonly VersionId[]) => Promise<Layout>;
}

export interface Outcome {
  /** Its written lines are those the file holds; its refused ones every line it does not. */
  readonly done: Sent;
  readonly respelled: readonly Respelled[];
  /** Lines whose bold or italic the words already have: nothing to change, and the line is as the file gives it. */
  readonly already: readonly Already[];
  /** The file as it is now. */
  readonly layout: Layout;
  /** The agent's files, each new piece's line with the anchor its add gave. */
  readonly agent: ReadonlyMap<string, string>;
  readonly after: VersionId;
  /** The undo record the save has left, which a second pass widens. */
  readonly wrote: Undo | null;
  /** Whether the pass wrote the file and put it back, since the file held none of its lines. */
  readonly putBack: boolean;
}

function outcomeOf(
  sent: Sent,
  failed: readonly string[],
  r: ReadBack,
): Pick<Outcome, "done" | "respelled" | "already"> {
  const why = "the save wrote nothing, since a check of the file failed (above)";
  const read =
    failed.length > 0
      ? {
          unheld: [...sent.written, ...sent.unchanged].map((change) => ({ change, why })),
          respelled: [],
          already: [],
        }
      : unheldOf(r, sent.written, sent.unchanged);
  const out = new Set(read.unheld.map((u) => u.change));
  return {
    done: {
      ...sent,
      written: sent.written.filter((c) => !out.has(c)),
      refused: [...sent.refused, ...read.unheld],
    },
    respelled: read.respelled,
    already: read.already,
  };
}

/** A quiet change is a step of another (a section set again), so it holds no line of its own. */
const holdsNone = (done: Sent): boolean => done.written.every((c) => c.quiet === true);

/** The pass's undo record, written once the pass moved the file: the first pass's widened to both. */
function undoOf(x: Pass, after: VersionId): Undo | null {
  if (after === x.before) return x.joins;
  const wrote = { before: x.joins?.before ?? x.before, after };
  const undos = readUndos(x.p);
  writeUndos(x.p, [...(x.joins === null ? undos : undos.slice(0, -1)), wrote]);
  return wrote;
}

export async function passOutcome(x: Pass): Promise<Outcome> {
  const { after } = x;
  const undos = readUndos(x.p);
  const wrote = undoOf(x, after);
  // `before` stays kept until the file is read back, so the file can go back to it.
  const layout = await x.layOut([x.before]);
  // A new piece's lines are the piece's once its add made it, whatever of them the save did not write.
  const pieces = [...x.sent.pieces.values()].filter((m) => layout.base.pieces.includes(m.anchor));
  const agent = withMadeAnchors(x.mine, pieces);
  const read = outcomeOf(x.sent, x.failed, {
    agent,
    base: x.base,
    disk: layout,
    made: x.sent.made,
    pieces: pieces.map((m) => m.anchor),
  });
  if (after === x.before || !holdsNone(read.done))
    return { ...read, layout, agent, after, wrote, putBack: false };
  const door = new DiskVersionDoor(x.p, x.host.file, null);
  await door.putBack((await door.read(x.host.file, x.before)).bytes);
  writeUndos(x.p, undos);
  const done: Sent = { ...read.done, written: [], applied: [], made: new Map(), pieces: new Map() };
  return {
    done,
    respelled: [],
    already: read.already,
    layout: await x.layOut([]),
    agent: x.mine,
    after: x.before,
    wrote: x.joins,
    putBack: true,
  };
}
