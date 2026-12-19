// A save whose only edits turn ↳ lines' one word: a comment's "comment" into "pending" or "accept", so that the comment
// that says a change (`Replace "..." with "..."`, `Delete "..."`, `Insert "..." after "..."`, as ao bring writes a
// clash's other side) becomes that change under the comment's own author and date, pending or written directly
// (core/bring/take.ts); and another author's pending change's "pending" into "comment", so that it becomes their
// comment saying it, the change rejected (core/bring/leave.ts), as a clash is left for the person to decide. The core's
// save writes every change of a save under one stamp, its author's; these are written beside it (verbs.ts tookSaved).
// Turned beside other edits, such a line is held (folder/docx/diff/attach.ts; beside an edit of its own line,
// turned-beside.ts).
import { readFileSync } from "node:fs";
import {
  DEFAULT_LIMITS,
  leaveChanges,
  openPackage,
  savePackage,
  takeComments,
  type LeaveAsk,
  type LeftChange,
  type Stamp,
  type TakeAsk,
  type Taken,
} from "@agentic-office/service/core";

const COMMENT = /^(\s*↳ )comment (#\S+ by [\s\S]*)$/u;
const TURNED = /^(\s*↳ )(pending|accept) (#\S+ by [\s\S]*)$/u;
/** A comment line's author and words: its quote, and a note on struck words after it, passed over. */
const WORDS = /^#\S+ by (.+?)(?: on "[\s\S]*?"(?: \([^()]*\))?)?: ([\s\S]*)$/u;
/** Another author's pending change's line, its kind, author, day and words, with "pending" or "comment". */
const PENDING =
  /^(\s*↳ )(pending|comment) ((?!#)\S.*?) by (.+), (\d{4}-\d{2}-\d{2}|no date)(?:: "([\s\S]*)")?$/u;

/** The edits of a save that only turns ↳ lines: comments made changes, and changes made comments. */
export interface Turned {
  readonly takes: readonly TakeAsk[];
  readonly leaves: readonly LeaveAsk[];
  /** Where each ask's ↳ line is: "body.md line 4". */
  readonly at: ReadonlyMap<TakeAsk | LeaveAsk, string>;
}

/** One changed line: a comment line turned, or a pending line turned, as an ask; null for any other change. */
function turnedLine(was: string, now: string): TakeAsk | LeaveAsk | null {
  const [p, q] = [PENDING.exec(was), PENDING.exec(now)];
  if (p !== null && q !== null && p[2] === "pending" && q[2] === "comment")
    return was.replace("↳ pending ", "↳ comment ") === now
      ? { kind: p[3] ?? "", author: p[4] ?? "", day: p[5] ?? "", text: p[6] ?? "" }
      : null;
  const a = COMMENT.exec(was);
  const b = TURNED.exec(now);
  if (a === null || b === null || a[1] !== b[1] || a[2] !== b[3]) return null;
  const w = WORDS.exec(a[2] ?? "");
  if (w === null) return null;
  return { author: w[1] ?? "", text: w[2] ?? "", mode: b[2] === "accept" ? "accept" : "pending" };
}

/** The line a turned ↳ line was before the agent turned it; null for a line that is not one turned. */
export function unturned(now: string): string | null {
  const b = TURNED.exec(now);
  const was =
    b !== null
      ? `${b[1] ?? ""}comment ${b[3] ?? ""}`
      : PENDING.exec(now)?.[2] === "comment"
        ? now.replace("↳ comment ", "↳ pending ")
        : null;
  return was !== null && turnedLine(was, now) !== null ? was : null;
}

/** The ↳ lines the folder's edits turn, when that is all its edits do; else null. `mine`: the agent's files. */
export function takesIn(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  mine: (path: string) => boolean,
): Turned | null {
  const takes: TakeAsk[] = [];
  const leaves: LeaveAsk[] = [];
  const at = new Map<TakeAsk | LeaveAsk, string>();
  if ([...now.keys()].some((path) => mine(path) && !base.has(path))) return null;
  for (const [path, was] of base) {
    const text = now.get(path);
    if (text === was || !mine(path)) continue;
    if (text === undefined) return null;
    const [a, b] = [was.split("\n"), text.split("\n")];
    if (a.length !== b.length) return null;
    for (const [i, line] of a.entries()) {
      if (line === b[i]) continue;
      const ask = turnedLine(line, b[i] ?? "");
      if (ask === null) return null;
      if ("mode" in ask) takes.push(ask);
      else leaves.push(ask);
      at.set(ask, `${path} line ${i + 1}`);
    }
  }
  return takes.length + leaves.length === 0 ? null : { takes, leaves, at };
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
  const r = takeComments(l.doc, asks.takes);
  if (!r.ok) return { ok: false, why: `${asks.at.get(r.ask) ?? "a ↳ line"}: ${r.why}` };
  return { ok: true, bytes: savePackage(r.doc), taken: r.taken, left: l.left };
}
