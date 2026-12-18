// A save whose only edits turn ↳ comment lines' "comment" into "pending" or "accept": each comment that says a change
// (`Replace "..." with "..."`, `Delete "..."`, as ao bring writes a clash's other side) becomes that change under the
// comment's own author and date, pending or written directly (core/bring/take.ts). The core's save writes every
// change of a save under one stamp, its author's; this one is written beside it (verbs.ts tookSaved). Turned beside
// other edits, such a line is held (folder/docx/diff/attach.ts).
import { readFileSync } from "node:fs";
import {
  DEFAULT_LIMITS,
  openPackage,
  savePackage,
  takeComments,
  type TakeAsk,
  type Taken,
} from "@agentic-office/service/core";

const COMMENT = /^(\s*↳ )comment (#\S+ by [\s\S]*)$/u;
const TURNED = /^(\s*↳ )(pending|accept) (#\S+ by [\s\S]*)$/u;
/** A comment line's author and words: its quote, and a note on struck words after it, passed over. */
const WORDS = /^#\S+ by (.+?)(?: on "[\s\S]*?"(?: \([^()]*\))?)?: ([\s\S]*)$/u;

/** One changed line: a comment line turned, as an ask; null for any other change. */
function turnedLine(was: string, now: string): TakeAsk | null {
  const a = COMMENT.exec(was);
  const b = TURNED.exec(now);
  if (a === null || b === null || a[1] !== b[1] || a[2] !== b[3]) return null;
  const w = WORDS.exec(a[2] ?? "");
  if (w === null) return null;
  return { author: w[1] ?? "", text: w[2] ?? "", mode: b[2] === "accept" ? "accept" : "pending" };
}

/** The comments the folder's edits turn into changes, when that is all its edits do; else null. `mine`: the agent's files. */
export function takesIn(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  mine: (path: string) => boolean,
): TakeAsk[] | null {
  const asks: TakeAsk[] = [];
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
      asks.push(ask);
    }
  }
  return asks.length === 0 ? null : asks;
}

/** The file's bytes with each asked comment made its change, or why one cannot be. */
export function takenFile(
  path: string,
  asks: readonly TakeAsk[],
):
  | { readonly ok: true; readonly bytes: Uint8Array; readonly taken: readonly Taken[] }
  | { readonly ok: false; readonly why: string } {
  const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS);
  if (!opened.ok) return { ok: false, why: opened.refusal.detail };
  const r = takeComments(opened.doc, asks);
  return r.ok ? { ok: true, bytes: savePackage(r.doc), taken: r.taken } : r;
}
