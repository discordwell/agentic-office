// What a save's receipt reads from the folder it left, beside the base it read: the pending changes this save wrote
// under a line, and the comments it left on deleted words only.
import type { FolderFile, LineAt } from "@agentic-office/contracts/folder";
import { NOT_SHOWN } from "@agentic-office/contracts/view";
import type { AnchorId } from "@agentic-office/types";
import { keptWith } from "../../core/kept.ts";
import { readAttach } from "../docx/parse/attach.ts";
import type { Excerpt } from "./excerpts.ts";

const UNDER = /^\s*↳ /u;

/** Where an anchor's line stands: its file's lines, and its place in them. */
interface Place {
  readonly lines: readonly string[];
  readonly at: number;
}
const placesBy = keptWith<ReadonlyMap<string, Place>>();

/** The first line of each anchor in a file. */
const placesIn = (f: FolderFile): ReadonlyMap<string, Place> =>
  placesBy(f, [], () => {
    const out = new Map<string, Place>();
    const lines = f.text.split("\n");
    lines.forEach((l, at) => {
      const anchor = /^\{([0-9a-z]+)\} /u.exec(l)?.[1];
      if (anchor !== undefined && !out.has(anchor)) out.set(anchor, { lines, at });
    });
    return out;
  });

/** Where an anchor's first line stands in a folder's files. */
const placeOf = (files: readonly FolderFile[], anchor: string): Place | undefined =>
  files.map((f) => placesIn(f).get(anchor)).find((p) => p !== undefined);

/** The session's own pending deletions and insertions listed under the line of `anchor`, in order. */
function ownPending(files: readonly FolderFile[], anchor: AnchorId): string[] {
  const place = placeOf(files, anchor);
  if (place === undefined) return [];
  const { lines, at } = place;
  const out: string[] = [];
  for (let k = at + 1; k < lines.length && UNDER.test(lines[k] ?? ""); k++) {
    const fact = readAttach((lines[k] ?? "").replace(UNDER, ""));
    if (fact.k === "pending" && fact.yours && fact.text !== null)
      if (fact.kind === "deletion" || fact.kind === "insertion")
        out.push(`${fact.kind}\n${fact.text}`);
  }
  return out;
}

/** The line of `anchor`, or null. */
export function anchorLine(files: readonly FolderFile[], anchor: AnchorId): string | null {
  const place = placeOf(files, anchor);
  return place?.lines[place.at] ?? null;
}

/**
 * The pending deletions and insertions this save wrote under a line, as the changes a reader of the file sees: a
 * deletion and the insertion after it are one, struck and typed whole. Two deletions whose words stand side by side
 * on the base line are one, as Word shows them: a stretch over two runs is struck a deletion a run, which the folder
 * lists apart. Null where they are as many as the folder diff's `spans` or more, as when each change stayed word by
 * word, or where the save wrote none.
 */
export function wholeSpans(
  base: readonly FolderFile[],
  after: readonly FolderFile[],
  anchor: AnchorId,
  spans: number,
): Excerpt[] | null {
  const had = ownPending(base, anchor);
  const fresh = ownPending(after, anchor).filter((p) => {
    const k = had.indexOf(p);
    if (k < 0) return true;
    had.splice(k, 1);
    return false;
  });
  const line = anchorLine(base, anchor) ?? "";
  const out: Excerpt[] = [];
  for (const p of fresh) {
    const [kind, text] = [p.slice(0, p.indexOf("\n")), p.slice(p.indexOf("\n") + 1)];
    const last = out.at(-1);
    const struck = last !== undefined && last.now === "" && last.was !== "";
    if (kind === "insertion" && struck)
      out[out.length - 1] = { was: last.was, now: text, whole: true };
    else if (kind === "deletion" && struck && line.includes(`${last.was}${text}`))
      out[out.length - 1] = { was: `${last.was}${text}`, now: "" };
    else out.push(kind === "deletion" ? { was: text, now: "" } : { was: "", now: text });
  }
  return out.length > 0 && out.length < spans && out.some((x) => x.whole === true) ? out : null;
}

interface CommentLine {
  readonly l: string;
  readonly line: number;
}
const commentsBy = keptWith<readonly CommentLine[]>();
/** A file's lines of a comment, with their numbers. */
const commentLines = (f: FolderFile): readonly CommentLine[] =>
  commentsBy(f, [], () => f.text.split("\n").flatMap((l, k) => (/^\s*↳ comment #/u.test(l) ? [{ l, line: k + 1 }] : [])));

/**
 * The comment lines of the folder the save left that read as on deleted words only, where the base listed the same
 * comment without it: the comments this save left where Word does not show them. Each with its line and its words up
 * to the mark.
 */
export function unshownOf(
  base: readonly FolderFile[],
  after: readonly FolderFile[],
): { readonly at: LineAt; readonly comment: string }[] {
  const mark = ` (${NOT_SHOWN}): `;
  const marked = after.flatMap((f) => commentLines(f).flatMap(({ l, line }) => (l.includes(mark) ? [{ l, at: { file: f.path, line } }] : [])));
  if (marked.length === 0) return [];
  const shown = base.flatMap((f) => commentLines(f).flatMap(({ l }) => (l.includes(mark) ? [] : [l])));
  return marked.flatMap(({ l, at }) => {
    const cut = l.indexOf(mark);
    const text = l.slice(cut + mark.length);
    return shown.some((s) => s.endsWith(`: ${text}`)) ? [{ at, comment: l.slice(0, cut).replace(UNDER, "") }] : [];
  });
}
