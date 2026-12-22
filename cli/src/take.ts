// A save whose only edits turn ↳ lines' one word: a comment's "comment" into "pending" or "accept", so that a comment ao
// set aside a change in (`Name suggested: replace "..." with "..."`, as ao bring writes a clash's other side) becomes
// that change under the reviewer's name and own date, pending or written directly (core/bring/take.ts; any other
// comment is refused); and another author's pending change's "pending" into "comment", so that it becomes their
// comment saying it, the change rejected (core/bring/leave.ts), as a clash is left for the person to decide. The core's
// save writes every change of a save under one stamp, its author's; these are written beside it (verbs.ts tookSaved).
// The line of a clash's other set-aside side deleted under a line whose comment is made its change is part of the take,
// which deletes that comment itself. Turned beside other edits, such a line is held (folder/docx/diff/attach.ts;
// beside an edit of its own line, turned-beside.ts).
import { readFileSync } from "node:fs";
import {
  asideNamed,
  DEFAULT_LIMITS,
  leaveChanges,
  openPackage,
  savePackage,
  takeComments,
  threadsOf,
  type LeaveAsk,
  type LeftChange,
  type SetAside,
  type Stamp,
  type TakeAsk,
  type Taken,
} from "@agentic-office/service/core";
import type { PendingChange } from "@agentic-office/contracts";
import { pendingLine } from "@agentic-office/contracts/view";
import { formedLine, readCommentLine } from "@agentic-office/service/folder";
import type { AnchorId } from "@agentic-office/types";

const COMMENT = /^(\s*↳ )comment (#\S+ by [\s\S]*)$/u;
const TURNED = /^(\s*↳ )(pending|accept) (#\S+ by [\s\S]*)$/u;
/** Another author's pending change's line, its kind, author, day and words, with "pending" or "comment". */
const PENDING =
  /^(\s*↳ )(pending|comment) ((?!#)\S.*?) by (.+), (?:\d{4}-\d{2}-\d{2}|no date)(?:: (?:"([\s\S]*)"|[\s\S]*))?$/u;

/** A set-aside comment's ↳ line deleted beside a comment made its change: its number and words. */
interface Dropped {
  readonly n: string;
  readonly text: string;
}

const isDropped = (ask: TakeAsk | Omit<LeaveAsk, "key"> | Dropped): ask is Dropped =>
  !("mode" in ask || "kind" in ask);

const ANCHOR = /^\{([0-9a-z]{6})\}/u;

/**
 * The edits of a save that only turns ↳ lines: comments made changes, and changes made comments; and the lines of
 * other set-aside comments it deletes beside them, which a comment made its change deletes when they say a change of
 * the same words (core/bring/take.ts).
 */
export interface Turned {
  readonly takes: readonly TakeAsk[];
  readonly leaves: readonly LeaveAsk[];
  readonly dropped: readonly Dropped[];
  /** Where each ask's ↳ line is: "body.md line 4". */
  readonly at: ReadonlyMap<TakeAsk | LeaveAsk | Dropped, string>;
}

/** One changed line: a comment line turned, or a pending line turned, as an ask; null for any other change. */
function turnedLine(was: string, typed: string): TakeAsk | Omit<LeaveAsk, "key"> | null {
  const now = formedLine(typed);
  const [p, q] = [PENDING.exec(was), PENDING.exec(now)];
  if (p !== null && q !== null && p[2] === "pending" && q[2] === "comment")
    return was.replace("↳ pending ", "↳ comment ") === now
      ? { kind: p[3] ?? "", author: p[4] ?? "", text: p[5] ?? "" }
      : null;
  const a = COMMENT.exec(was);
  const b = TURNED.exec(now);
  if (a === null || b === null || a[1] !== b[1] || a[2] !== b[3]) return null;
  const w = readCommentLine(`comment ${a[2] ?? ""}`);
  if (w === null) return null;
  const mode = b[2] === "accept" ? "accept" : "pending";
  return { n: w.read.n, author: w.read.author, authors: w.authors, text: w.read.text, mode };
}

/** A set-aside comment's ↳ line, as one deleted; null for any other line. */
function droppedLine(was: string, asides: readonly SetAside[]): Dropped | null {
  const a = COMMENT.exec(was);
  const w = a === null ? null : readCommentLine(`comment ${a[2] ?? ""}`);
  if (w === null || asideNamed(asides, w.authors, w.read.text) === null) return null;
  return { n: w.read.n, text: w.read.text };
}

/** The line a turned ↳ line was before the agent turned it; null for a line that is not one turned. */
export function unturned(typed: string): string | null {
  const now = formedLine(typed);
  const b = TURNED.exec(now);
  const was =
    b !== null
      ? `${b[1] ?? ""}comment ${b[3] ?? ""}`
      : PENDING.exec(now)?.[2] === "comment"
        ? now.replace("↳ comment ", "↳ pending ")
        : null;
  return was !== null && turnedLine(was, now) !== null ? was : null;
}

/** An edited line of a file: a turned ↳ line or a set-aside comment's line deleted, where, and the line it is under. */
interface Edit {
  readonly ask: TakeAsk | LeaveAsk | Dropped;
  readonly at: string;
  readonly owner: string;
}

/** The pending changes the ↳ lines under the line of an anchor list, in their order. */
type PendingUnder = (anchor: AnchorId) => readonly PendingChange[];

/** A file's edited lines, when each one turns a ↳ line or deletes a set-aside comment's; else null. */
function editsOf(
  path: string,
  was: string,
  text: string,
  asides: readonly SetAside[],
  pendingUnder: PendingUnder,
): Edit[] | null {
  const b = text.split("\n");
  const out: Edit[] = [];
  let [j, owner] = [0, ""];
  /** The ↳ lines so far under the owner's line. Two can read alike; each is the change at its place among those. */
  let under: string[] = [];
  const keyOf = (line: string) =>
    pendingUnder(owner as AnchorId).filter((c) => pendingLine(c) === line)[
      under.filter((l) => l === line).length
    ]?.key ?? null;
  for (const line of was.split("\n")) {
    const anchor = ANCHOR.exec(line)?.[1];
    if (anchor !== undefined) [owner, under] = [anchor, []];
    const now = b[j];
    if (line !== now) {
      const ask = turnedLine(line, now ?? "") ?? droppedLine(line, asides);
      if (ask === null) return null;
      const keyed = "kind" in ask ? { ...ask, key: keyOf(line.trim()) } : ask;
      out.push({ ask: keyed, at: `${path} line ${j + 1}`, owner: `${path} ${owner}` });
      if (!isDropped(ask)) j++;
    } else j++;
    under.push(line.trim());
  }
  return j === b.length ? out : null;
}

/**
 * The ↳ lines the folder's edits turn, when that is all its edits do; else null. `mine`: the agent's files. `asides`:
 * the changes the file holds set aside in comments. `pendingUnder`: the changes a line's ↳ lines list.
 */
export function takesIn(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  mine: (path: string) => boolean,
  asides: readonly SetAside[],
  pendingUnder: PendingUnder,
): Turned | null {
  if ([...now.keys()].some((path) => mine(path) && !base.has(path))) return null;
  const edits: Edit[] = [];
  for (const [path, was] of base) {
    const text = now.get(path);
    if (text === was || !mine(path)) continue;
    const of = text === undefined ? null : editsOf(path, was, text, asides, pendingUnder);
    if (of === null) return null;
    edits.push(...of);
  }
  const takes = edits.flatMap((e) => ("mode" in e.ask ? [e.ask] : []));
  const leaves = edits.flatMap((e) => ("kind" in e.ask ? [e.ask] : []));
  const dropped = edits.flatMap((e) => (isDropped(e.ask) ? [e.ask] : []));
  // A set-aside comment's line deleted under a line no comment is made its change under is another edit of the save.
  const taken = new Set(edits.flatMap((e) => ("mode" in e.ask ? [e.owner] : [])));
  if (edits.some((e) => isDropped(e.ask) && !taken.has(e.owner))) return null;
  const at = new Map(edits.map((e) => [e.ask, e.at] as const));
  return takes.length + leaves.length === 0 ? null : { takes, leaves, dropped, at };
}

/**
 * The file's bytes with each asked change made a comment under `stamp`, then each asked comment made its change, or
 * why not.
 */
export function takenFile(
  path: string,
  asks: Turned,
  stamp: Stamp,
):
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly taken: readonly Taken[];
      readonly left: readonly LeftChange[];
    }
  | { readonly ok: false; readonly why: string } {
  const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS);
  if (!opened.ok) return { ok: false, why: opened.refusal.detail };
  const l = leaveChanges(opened.doc, asks.leaves, stamp);
  if (!l.ok) return { ok: false, why: `${asks.at.get(l.ask) ?? "a ↳ line"}: ${l.why}` };
  const r = takeComments(l.doc, asks.takes, stamp.author, threadsOf(opened.doc));
  if (!r.ok) return { ok: false, why: `${asks.at.get(r.ask) ?? "a ↳ line"}: ${r.why}` };
  const kept = notDropped(asks.dropped, r.taken);
  if (kept !== undefined)
    return {
      ok: false,
      why: `${asks.at.get(kept) ?? "a ↳ line"}: comment #${kept.n}'s line is deleted, and no comment this save makes its change deletes that comment, as it says a change of other words: put its line back and save, then delete it in a save of its own`,
    };
  return { ok: true, bytes: savePackage(r.doc), taken: r.taken, left: l.left };
}

/** The first deleted set-aside comment's line that no take deleted the comment of; undefined when each one did. */
function notDropped(dropped: readonly Dropped[], taken: readonly Taken[]): Dropped | undefined {
  const gone = taken.flatMap((t) => t.dropped);
  return dropped.find((d) => {
    const k = gone.indexOf(d.text);
    if (k >= 0) gone.splice(k, 1);
    return k < 0;
  });
}
