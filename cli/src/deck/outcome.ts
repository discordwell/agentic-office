// What a save's lines came to, read from the file after the close. A close that wrote nothing makes every line not
// written, with the check that stopped it; else each line the file does not hold is not written, with what the file
// holds there. A pass that wrote the file and whose every line the file read back does not hold wrote nothing a
// line asked: the file is put back to its bytes before the pass, as ao undo puts it back, the pass's undo record
// goes, and the folder is laid out from the file as it is again. A pass whose file holds some of its lines and not
// others is put back too and written again without those others, so a line the receipt says is not written is not
// in the file. A receipt that says no line was written is so of a file as it was.
import type { VersionId } from "@agentic-office/files";
import { DiskVersionDoor } from "@agentic-office/host/door";
import {
  readUndos,
  writeUndos,
  type HostRecord,
  type Paths,
  type Undo,
} from "@agentic-office/host/state";
import type { Change } from "./change.ts";
import type { DeckBase, Layout } from "./folder.ts";
import { unheldOf, type Already, type ReadBack, type Respelled, type Unheld } from "./held.ts";
import { writtenEarly } from "./waits.ts";
import { withMadeAnchors } from "./new-piece.ts";
import type { Sent } from "./send.ts";

/** A turn's writes: what it sent, the checks that stopped its close (none when it wrote), the file's version after. */
export interface Turned {
  readonly sent: Sent;
  readonly failed: readonly string[];
  readonly after: VersionId;
}

/**
 * A pass's lines to read back: `before` the file's version before the pass, `joins` the first pass's undo record when
 * this is the second.
 */
export interface Pass<T extends Turned> {
  readonly p: Paths;
  readonly host: HostRecord;
  readonly base: DeckBase;
  /** The agent's files as the save read them. */
  readonly mine: ReadonlyMap<string, string>;
  readonly turned: T;
  readonly before: VersionId;
  readonly joins: Undo | null;
  /** The file laid out as it is on disk now, in a turn of its own that keeps the versions named. */
  readonly layOut: (keep: readonly VersionId[]) => Promise<Layout>;
  /**
   * The pass's changes but `without` written again, in a turn of its own, onto the file as it was before the pass;
   * those of `late` after the others, as a deletion that waits (waits.ts).
   */
  readonly again: (without: ReadonlySet<Change>, late: ReadonlySet<Change>) => Promise<T>;
}

export interface Outcome<T extends Turned> {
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
  /** The turn whose writes the file holds. */
  readonly turned: T;
}

/** Times a pass is written again without the lines its file did not hold. */
const AGAIN = 2;

interface Read {
  readonly done: Sent;
  readonly unheld: readonly Unheld[];
  readonly respelled: readonly Respelled[];
  readonly already: readonly Already[];
}

function outcomeOf(sent: Sent, failed: readonly string[], r: ReadBack): Read {
  const why = "the save wrote nothing, since a check of the file failed (above)";
  const read =
    failed.length > 0
      ? {
          unheld: [...sent.written, ...sent.unchanged].map((change) => ({
            change,
            why,
            now: null,
          })),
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
    unheld: read.unheld,
    respelled: read.respelled,
    already: read.already,
  };
}

/** A quiet change is a step of another (a section set again), so it holds no line of its own. */
const holdsNone = (done: Sent): boolean => done.written.every((c) => c.quiet === true);

/** The pass's undo record, written once the pass moved the file: the first pass's widened to both. */
function undoOf(x: Pass<Turned>, after: VersionId): Undo | null {
  if (after === x.before) return x.joins;
  const wrote = { before: x.joins?.before ?? x.before, after };
  const undos = readUndos(x.p);
  writeUndos(x.p, [...(x.joins === null ? undos : undos.slice(0, -1)), wrote]);
  return wrote;
}

/** The file put back to its bytes before the pass, and the undo records as they were. */
async function putBack(x: Pass<Turned>, undos: readonly Undo[]): Promise<void> {
  const door = new DiskVersionDoor(x.p, x.host.file, null);
  await door.putBack((await door.read(x.host.file, x.before)).bytes);
  writeUndos(x.p, undos);
}

/** A line left out of a pass written again, with what the file held there when it was written. */
function leftOut(u: Unheld): { change: Change; why: string } {
  const held = u.now === null ? "did not hold it" : `held ${JSON.stringify(u.now)} there`;
  return {
    change: u.change,
    why: `the file read back after writing it ${held}, so the save wrote the file again without this line`,
  };
}

/** The file read back after the turn's writes, against the agent's lines. */
async function readOnce<T extends Turned>(x: Pass<T>, turned: T) {
  const layout = await x.layOut([x.before]);
  // A new piece's lines are the piece's once its add made it, whatever of them the save did not write.
  const pieces = [...turned.sent.pieces.values()].filter((m) =>
    layout.base.pieces.includes(m.anchor),
  );
  const agent = withMadeAnchors(x.mine, pieces);
  const read = outcomeOf(turned.sent, turned.failed, {
    agent,
    base: x.base,
    disk: layout,
    made: turned.sent.made,
    pieces: pieces.map((m) => m.anchor),
  });
  return { layout, agent, read };
}

export async function passOutcome<T extends Turned>(x: Pass<T>): Promise<Outcome<T>> {
  const undos = readUndos(x.p);
  let turned = x.turned;
  // The lines the pass, written again, left out, each with why.
  const left: { change: Change; why: string }[] = [];
  // The deletions the pass, written again, sends after the lines written in their place.
  const late = new Set<Change>();
  for (let k = 0; ; k++) {
    const { after } = turned;
    const wrote = undoOf(x, after);
    // A deletion written before the line written in its place was refused: the pass goes again, the deletion after
    // that line, so it waits for it.
    const early = turned.failed.length === 0 && after !== x.before ? writtenEarly(turned.sent) : [];
    if (early.length > 0 && k < AGAIN) {
      await putBack(x, undos);
      for (const c of early) late.add(c.from ?? c);
      turned = await x.again(new Set(left.map((u) => u.change.from ?? u.change)), late);
      continue;
    }
    // `before` stays kept until the file is read back, so the file can go back to it.
    const { layout, agent, read } = await readOnce(x, turned);
    const done: Sent = { ...read.done, refused: [...read.done.refused, ...left] };
    const some = after !== x.before && !holdsNone(read.done);
    if (some && read.unheld.length > 0 && turned.failed.length === 0 && k < AGAIN) {
      await putBack(x, undos);
      left.push(...read.unheld.map(leftOut));
      turned = await x.again(new Set(left.map((u) => u.change.from ?? u.change)), late);
      continue;
    }
    if (!some && after !== x.before) {
      await putBack(x, undos);
      return {
        done: { ...done, written: [], applied: [], made: new Map(), pieces: new Map() },
        respelled: [],
        already: read.already,
        layout: await x.layOut([]),
        agent: x.mine,
        after: x.before,
        wrote: x.joins,
        putBack: true,
        turned,
      };
    }
    const { respelled, already } = read;
    return { done, respelled, already, layout, agent, after, wrote, putBack: false, turned };
  }
}
