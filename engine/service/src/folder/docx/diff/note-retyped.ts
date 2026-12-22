// A note's line of notes.md typed again without its {anchor}: which of the document's notes it is, by its words, by the
// number of a mark still in place, or, numbered anew, by most of its words at the note's place in the body, and its
// anchor and its place among the others put back. A line given the number of a note deleted, whose mark stands at other
// words, is a new note's (new-notes.ts).
import type { FolderLine, FolderNote } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import {
  marksIn,
  newNoteTakes,
  noteWords,
  ownMark,
  wordsBefore,
  type BaseNote,
} from "./note-readings.ts";

type Block = Extract<FolderLine, { kind: "block" }>;

/**
 * The notes' marks the body has after the words they were on (`word`), on their line (`line`), and there while the words
 * each was on stand without it (`along`): it was moved along the line, and its words not edited.
 */
interface Standing {
  readonly word: ReadonlySet<string>;
  readonly line: ReadonlySet<string>;
  readonly along: ReadonlySet<string>;
  /** The mark that stands alone after the words a note's was on, by the note's own. */
  readonly there: ReadonlyMap<string, string>;
  /** Those no line showed, as in a content control kept as it is, nor shows now. */
  readonly unshown: ReadonlySet<string>;
}

/** Whether a line has these words, `after` as marksIn reads it, in one of its paragraphs, whole. */
function holds(l: FolderLine, after: string): boolean {
  const paras = l.kind === "block" ? [l.text] : l.kind === "row" ? l.cells.flat() : [];
  return paras.some((ts) =>
    ` ${wordsBefore(ts)}`
      .split(` ${after}`)
      .slice(1)
      .some((rest) => !/^[\p{L}\p{N}]/u.test(rest)),
  );
}

function standing(base: readonly BaseNote[], body: readonly FolderLine[]): Standing {
  const [word, line, along] = [new Set<string>(), new Set<string>(), new Set<string>()];
  const there = new Map<string, string>();
  const unshown = new Set<string>();
  const marks = marksIn(body);
  for (const { mark, placed: was } of base) {
    if (was === null && !marks.some((m) => m.mark === mark)) unshown.add(mark);
    const [m, more] = marks.filter((x) => was !== null && x.on === was.on && x.after === was.after);
    if (m !== undefined && more === undefined) there.set(mark, m.mark);
    for (const m of marks) {
      if (was === null || m.mark !== mark) continue;
      if (m.after === was.after) word.add(mark);
      if (m.on === was.on) line.add(mark);
    }
    const on = line.has(mark) && !word.has(mark) ? was?.on : undefined;
    const now = on === undefined ? undefined : body.find((l) => l.kind !== "attach" && l.anchor === on);
    if (now !== undefined && was !== null && holds(now, was.after)) along.add(mark);
  }
  return { word, line, along, there, unshown };
}

/** Whether two notes' words are mostly the same ones: half of the longer's at least. */
function mostly(a: string, b: string): boolean {
  const [one, two] = [a.split(/\s+/u), b.split(/\s+/u)];
  const left = [...two];
  const shared = one.filter((w) => {
    const k = left.indexOf(w);
    if (k >= 0) left.splice(k, 1);
    return k >= 0;
  });
  return shared.length * 2 >= Math.max(one.length, two.length);
}

/** Whether `l` stands in notes.md where note `n` does: after the lines of the notes before it, before those after it. */
function inOrder(mine: readonly FolderLine[], base: readonly BaseNote[], l: Block, n: BaseNote): boolean {
  const orders = new Map(base.map((x, k) => [x.paras[0], k] as const));
  const own = orders.get(n.paras[0]) ?? 0;
  const at = mine.indexOf(l);
  return mine.every((x, k) => {
    const o = x.kind === "attach" || x.anchor === "new" ? undefined : orders.get(x.anchor);
    return o === undefined || o < own === k < at;
  });
}

/**
 * The note of the base each line typed with no anchor is, of those whose anchor no line has: one with its words, or
 * one with its number, its words then edited, while its mark stands after the words it was on, or on its line where
 * the line typed stands in the note's place; or one of another number whose mark stands where the note's did, with most
 * of its words. One typed in another place, or whose mark was moved along its line, is a new note given the number of
 * one deleted; but in the note's place, one with marks that a new note takes none of is the note. One of a number that
 * no line showed, in the document or now, is that note's: a new note stands at a mark.
 */
function retyped(
  mine: readonly FolderLine[],
  base: readonly BaseNote[],
  stands: Standing,
): Map<FolderLine, BaseNote> {
  const held = new Set(mine.flatMap((l) => (l.kind === "attach" ? [] : [l.anchor])));
  const left = new Set(base.filter((n) => !held.has(n.paras[0] ?? "new")));
  const out = new Map<FolderLine, BaseNote>();
  for (const same of [
    (l: Block, n: BaseNote) => n.words !== "" && noteWords(l) === n.words,
    (l: Block, n: BaseNote) =>
      ownMark(l) === n.mark &&
      (stands.word.has(n.mark) ||
        stands.unshown.has(n.mark) ||
        (stands.line.has(n.mark) &&
          inOrder(mine, base, l, n) &&
          !(stands.along.has(n.mark) && newNoteTakes(l.text.slice(1))))),
    (l: Block, n: BaseNote) => stands.there.get(n.mark) === ownMark(l) && mostly(noteWords(l), n.words),
  ])
    for (const l of mine) {
      if (l.kind !== "block" || l.anchor !== "new" || ownMark(l) === null || out.has(l)) continue;
      const [note, more] = [...left].filter((n) => same(l, n));
      if (note === undefined || more !== undefined) continue;
      out.set(l, note);
      left.delete(note);
    }
  return out;
}

/**
 * The lines with each note in `restored`, by its first line, among the others by the order of the document's notes: a
 * note's place in notes.md says nothing, since Word numbers notes by their marks.
 */
function inPlaces(
  lines: readonly FolderLine[],
  base: readonly BaseNote[],
  restored: ReadonlySet<FolderLine>,
): readonly FolderLine[] {
  const orders = new Map(base.map((n, k) => [n.paras[0], k] as const));
  const notes: { readonly order: number | null; readonly moves: boolean; readonly lines: FolderLine[] }[] = [];
  for (const l of lines) {
    const order = l.kind === "attach" || l.anchor === "new" ? undefined : orders.get(l.anchor);
    if (order === undefined && ownMark(l) === null && notes.length > 0) notes.at(-1)?.lines.push(l);
    else notes.push({ order: order ?? null, moves: restored.has(l), lines: [l] });
  }
  const placed = notes.filter((n) => !n.moves);
  for (const n of notes.filter((x) => x.moves)) {
    const next = placed.findIndex((x) => (x.order ?? -1) > (n.order ?? 0));
    placed.splice(next < 0 ? placed.length : next, 0, n);
  }
  return placed.flatMap((n) => n.lines);
}

/**
 * The agent's notes.md with each line that is a note's typed again under its anchor, the lines after it its next
 * paragraphs in order; and with its mark on a note's first line that lacks the colon after it.
 */
export function withAnchors(
  mine: readonly FolderLine[],
  base: readonly BaseNote[],
  body: readonly FolderLine[],
): { readonly lines: readonly FolderLine[]; readonly restored: readonly FolderNote[] } {
  const notes = retyped(mine, base, standing(base, body));
  const first = new Map(base.map((n) => [n.paras[0], n.mark] as const));
  const held = new Set(mine.flatMap((l) => (l.kind === "attach" ? [] : [l.anchor])));
  const restored: FolderNote[] = [];
  const back = new Set<FolderLine>();
  let next: AnchorId[] = [];
  const lines = mine.map((l): FolderLine => {
    if (l.kind !== "block") return l;
    const mark = ownMark(l);
    if (l.anchor !== "new") {
      next = [];
      const lacks = mark === null ? first.get(l.anchor) : undefined;
      return lacks === undefined
        ? l
        : { ...l, text: [{ t: "atom", atom: "note_ref", token: lacks }, ...l.text] };
    }
    const note = notes.get(l);
    if (note !== undefined || mark !== null) next = [...(note?.paras ?? [])];
    const anchor = next.shift();
    if (anchor === undefined || held.has(anchor)) return l;
    restored.push({ note: "anchor_restored", at: l.at });
    const own = { ...l, anchor };
    if (first.has(anchor)) back.add(own);
    return own;
  });
  return { lines: back.size === 0 ? lines : inPlaces(lines, base, back), restored };
}
