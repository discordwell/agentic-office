// A new note typed under a number another note keeps: its [^N] stands twice in the body and twice in notes.md. The mark
// where the base has that note's is that note's; the other is the new note's, which takes a number no note has.
import type { FolderLine, LineAt } from "@agentic-office/contracts/folder";
import { NOTES_FILE } from "../parse/file.ts";
import { marksIn, ownMark, type BaseNote } from "./note-readings.ts";

type Lines = ReadonlyMap<string, readonly FolderLine[]>;
type Block = Extract<FolderLine, { kind: "block" }>;

export const lineKey = (at: LineAt): string => `${at.file}:${at.line}`;

interface Renamed {
  readonly lines: Lines;
  /** By "file:line", the mark that line shows and the free number it is read as. */
  readonly on: ReadonlyMap<string, readonly [string, string]>;
}

const isMark = (t: Block["text"][number], mark: string): boolean =>
  t.t === "atom" && t.token === mark;

const anchorOf = (l: FolderLine | undefined): string | null =>
  l === undefined || l.kind === "attach" ? null : l.anchor;

/** The line's `k`th mark `from` as `to`. */
function renamed(l: Block, k: number, from: string, to: string): Block {
  let seen = -1;
  const text = l.text.map((t) => (isMark(t, from) && ++seen === k && t.t === "atom" ? { ...t, token: to } : t));
  return { ...l, text };
}

/** The new note's place in the body, where `note` has the other `[^N]`; null when no one place is the new one's. */
function placeOf(lines: readonly FolderLine[], note: BaseNote, mark: string): { line: Block; k: number } | null {
  const all = lines.flatMap((line) =>
    marksIn([line])
      .filter((m) => m.mark === mark)
      .map((m, k) => ({ line, k, own: m.after === note.placed?.after && m.on === note.placed.on })),
  );
  const [other, more] = all.filter((m) => !m.own);
  return all.length === 2 && other !== undefined && more === undefined && other.line.kind === "block"
    ? { line: other.line, k: other.k }
    : null;
}

export function partTwice(now: Lines, base: readonly BaseNote[]): Renamed {
  const notes = now.get(NOTES_FILE) ?? [];
  const body = [...now].flatMap(([path, ls]) => (path === NOTES_FILE ? [] : ls));
  const swap = new Map<FolderLine, FolderLine>();
  const on = new Map<string, readonly [string, string]>();
  let top = 0;
  for (const m of [...marksIn(body), ...marksIn(notes), ...base])
    top = Math.max(top, Number(m.mark.slice(4, -1)));
  for (const l of notes) {
    const mark = ownMark(l);
    if (l.kind !== "block" || l.anchor !== "new" || mark === null) continue;
    const [same, more] = notes.filter((x) => x !== l && ownMark(x) === mark);
    const note = more === undefined ? base.find((n) => n.paras[0] === anchorOf(same)) : undefined;
    const place = note === undefined ? null : placeOf(body, note, mark);
    if (place === null) continue;
    const free = `${mark.slice(0, 4)}${++top}⟧`;
    const line = swap.get(place.line) ?? place.line;
    swap.set(l, renamed(l, 0, mark, free));
    if (line.kind === "block") swap.set(place.line, renamed(line, place.k, mark, free));
    for (const at of [l.at, place.line.at]) on.set(lineKey(at), [mark, free]);
  }
  if (swap.size === 0) return { lines: now, on };
  return { lines: new Map([...now].map(([p, ls]) => [p, ls.map((l) => swap.get(l) ?? l)])), on };
}
