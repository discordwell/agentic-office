// A ↳ line turned in a save that also edits the line it is under: a comment's "comment" into "pending" or "accept", or
// another author's pending change's "pending" into "comment". Such a line is saved on its own (take.ts), so the save
// reads it as the folder had it and writes the edit, and the line is turned again in the folder as laid out after, for
// a save with no other edit to make. An edit of the words the turned line's comment or insertion is on would leave
// that save nothing to find: the save is refused, naming the edit's line and words and the edit to leave for later.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { writeAtomic } from "@agentic-office/host/state";
import { readCommentWords } from "@agentic-office/service/folder";
import { unturned } from "./take.ts";

const ANCHOR = /^\{([0-9a-z]{6})\}/u;
/** A turned insertion's line: its words. */
const INSERTED = /^\s*↳ comment insertion by .+, (?:\d{4}-\d{2}-\d{2}|no date): "([\s\S]*)"$/u;

const TAKE =
  "A comment made into its change is saved on its own: this line stays as you turned it, and a save with no other edit makes the change.";
const LEAVE =
  "A pending change set aside in a comment is saved on its own: this line stays as you turned it, and a save with no other edit makes the comment.";

/** A turned ↳ line held for a save of its own: its file, the line as the base has it and as turned, its line's anchor. */
export interface Held {
  readonly path: string;
  readonly was: string;
  readonly now: string;
  readonly owner: string;
}

export interface Beside {
  /** Each file whose held lines the save reads as the base has them, by path. */
  readonly over: ReadonlyMap<string, string>;
  readonly held: readonly Held[];
  /** Each line refused: "body.md line 2: …". */
  readonly refused: readonly string[];
}

/** The words of the line with this anchor, its {anchor}+ lines joined; null when no line has it. */
function wordsOf(lines: readonly string[], anchor: string): string | null {
  const own = lines.filter((l) => l.startsWith(`{${anchor}}`));
  if (own.length === 0) return null;
  return own.map((l) => l.replace(/^\{[0-9a-z]{6}\}\+? ?/u, "")).join(" ");
}

const count = (text: string, words: string): number =>
  words === "" ? 0 : text.split(words).length - 1;

/** The words where two texts differ, the words both share at each end left out. */
function differing(a: string, b: string): readonly [string, string] {
  const [x, y] = [a.split(" "), b.split(" ")];
  let head = 0;
  while (head < x.length && head < y.length && x[head] === y[head]) head++;
  let tail = 0;
  while (tail < x.length - head && tail < y.length - head && x.at(-1 - tail) === y.at(-1 - tail))
    tail++;
  return [x.slice(head, x.length - tail).join(" "), y.slice(head, y.length - tail).join(" ")];
}

/** A comment line turned into "pending" or "accept": that word, its number and the words it is on, when it has some. */
function turnedOn(line: string): { readonly verb: string; readonly n: string; readonly quote: string } | null {
  const verb = /^\s*↳ (pending|accept) #/u.exec(line)?.[1];
  const read = readCommentWords(line.replace(/^\s*↳ (?:pending|accept) /u, "comment "));
  return verb === undefined || read === null || read.quote === ""
    ? null
    : { verb, n: read.n, quote: read.quote };
}

/** Why a turned line is refused beside an edit of its words, and the edit to leave for the next save. */
function blocked(
  at: number,
  line: string,
  words: string,
  of: number,
  [from, to]: readonly [string, string],
): string {
  const on = turnedOn(line);
  const [turned, does, back] =
    on === null
      ? [`this line turned into "comment"`, `sets the pending insertion "${words}" aside`, "pending"]
      : [
          `comment #${on.n} turned into "${on.verb}"`,
          `makes the change it says of "${words}"`,
          "comment",
        ];
  return `line ${at}: ${turned} ${does}, which this save also edits in line ${of} ("${from}" → "${to}"); made after that edit, it would find no "${words}". Leave the edit for the next save: write "${from}" for "${to}" in line ${of} again and save to make this line's change. Or turn line ${at} back into "${back}" to make the edit alone.`;
}

/**
 * The ↳ lines the agent turned under a line the same save edits: held, each read as the base has it, or refused where
 * the edit changes the words its comment or insertion is on. `mine`: the agent's files.
 */
export function turnedBeside(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  mine: (path: string) => boolean,
): Beside {
  const over = new Map<string, string>();
  const held: Held[] = [];
  const refused: string[] = [];
  for (const [path, text] of now) {
    const was = base.get(path);
    if (was === undefined || was === text || !mine(path)) continue;
    const before = was.split("\n");
    const kept = new Set(before);
    const lines = text.split("\n");
    let owner: { readonly anchor: string; readonly at: number } | null = null;
    const out = lines.map((line, i) => {
      const a = ANCHOR.exec(line)?.[1];
      if (a !== undefined) {
        if (owner?.anchor !== a) owner = { anchor: a, at: i + 1 };
        return line;
      }
      const back = unturned(line);
      if (owner === null || back === null || kept.has(line) || !kept.has(back)) return line;
      const [then, edited] = [wordsOf(before, owner.anchor), wordsOf(lines, owner.anchor)];
      if (then === null || edited === null || then === edited) return line;
      const words = turnedOn(line)?.quote ?? INSERTED.exec(line)?.[1] ?? "";
      const span = differing(then, edited);
      // An edit that rewrites the words, though they stand elsewhere in the line too, leaves the take nothing to find.
      if (count(then, words) !== count(edited, words) || (words !== "" && span[0].includes(words))) {
        refused.push(`${path} ${blocked(i + 1, line, words, owner.at, span)}`);
        return line;
      }
      held.push({ path, was: back, now: line, owner: owner.anchor });
      return back;
    });
    if (out.some((l, i) => l !== lines[i])) over.set(path, out.join("\n"));
  }
  return { over, held, refused };
}

/** The anchor of the line a line of these is under; null above every anchored line. */
function ownerOf(lines: readonly string[], k: number): string | null {
  for (let i = k; i >= 0; i--) {
    const a = ANCHOR.exec(lines[i] ?? "")?.[1];
    if (a !== undefined) return a;
  }
  return null;
}

const NOT_WRITTEN = "Not written, and left in your files as you wrote them:";

/** Where `line` stands under the anchored line `owner`, else anywhere in the file; -1 where it is nowhere. */
function lineAt(lines: readonly string[], line: string, owner: string): number {
  const under = lines.findIndex((l, k) => l === line && ownerOf(lines, k) === owner);
  return under >= 0 ? under : lines.indexOf(line);
}

/**
 * Each held line turned again where the save laid its place out anew, as it stands where the save held that place as
 * written (beside a line it refused), and the receipt's line for each.
 */
export function turnedAgain(folder: string, held: readonly Held[]): string[] {
  return held.map((h) => {
    const file = join(folder, h.path);
    const lines = existsSync(file) ? readFileSync(file, "utf8").split("\n") : [];
    const left = lineAt(lines, h.now, h.owner);
    const k = left >= 0 ? left : lineAt(lines, h.was, h.owner);
    if (k < 0)
      return `- ${h.path}: not kept as you turned it, as the folder laid out now does not show the line it turned: ${h.now.trim()}. Turn that line again, and save with no other edit.`;
    if (left < 0) {
      lines[k] = h.now;
      writeAtomic(file, lines.join("\n"));
    }
    return `- ${h.path} line ${k + 1}: ${h.was.trimStart().startsWith("↳ pending ") ? LEAVE : TAKE}`;
  });
}

/** The receipt with the held lines at the end of its list of lines not written, or under that list's heading. */
export function withHeld(receipt: string, turned: readonly string[]): string {
  if (turned.length === 0) return receipt;
  const lines = receipt.split("\n");
  const head = lines.indexOf(NOT_WRITTEN);
  if (head < 0) return [receipt, NOT_WRITTEN, ...turned].join("\n");
  let end = head + 1;
  while (/^(?:- | {2})/u.test(lines[end] ?? "")) end++;
  return [...lines.slice(0, end), ...turned, ...lines.slice(end)].join("\n");
}
