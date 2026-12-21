// Which note each [^N] of the agent's folder names. A note is its notes.md line, {anchor} [^N]: words, and Word numbers
// notes itself, so an N typed otherwise there or in the body names the same note: here every mark is given the number
// its note has in the base, and a new note's a number no note has, before the lines are compared (note-readings.ts).
// A notes.md line typed again without its {anchor} takes it back.
import type { InlineToken } from "@agentic-office/contracts";
import type {
  FolderLine,
  FolderNote,
  FolderProblem,
  LineAt,
} from "@agentic-office/contracts/folder";
import { atomText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { remarked } from "../note-marks.ts";
import { NOTES_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import {
  baseNotes,
  marksIn,
  noteWords,
  ownMark,
  readMarks,
  type BaseNote,
  type Placed,
  type Shown,
} from "./note-readings.ts";
import { lineKey, partTwice } from "./note-twice.ts";

type Lines = ReadonlyMap<string, readonly FolderLine[]>;
type Marks = ReadonlyMap<string, string>;
type Block = Extract<FolderLine, { kind: "block" }>;

export interface NoteNames {
  /** The agent's lines with each mark as the base numbers its note, and each notes.md line with its anchor. */
  readonly lines: Lines;
  /** The marks a line shows that the save reads as others, by the mark shown. */
  readonly on: (at: LineAt) => Marks;
  /** The marks whose notes.md line a save cannot read, and that line: a line given one waits with it. */
  readonly unread: ReadonlyMap<string, LineAt>;
  /** Marks whose notes are deleted in notes.md, each with the marks there that no mark of the body names. */
  readonly unsure: ReadonlyMap<string, readonly string[]>;
  /** The notes.md lines whose anchor was put back. */
  readonly restored: readonly FolderNote[];
}

/** A line, or a row's cells, with its marks as `marks` reads them. */
export function withMarks(l: FolderLine, marks: Marks): FolderLine {
  const to = (t: InlineToken): InlineToken =>
    t.t === "atom" && marks.has(t.token) ? { ...t, token: marks.get(t.token) ?? t.token } : t;
  if (marks.size === 0) return l;
  if (l.kind === "block") return { ...l, text: l.text.map(to) };
  return l.kind === "row" ? { ...l, cells: l.cells.map((c) => c.map((p) => p.map(to))) } : l;
}

/**
 * The note of the base each line typed with no anchor is, of those whose anchor no line has: one with its words, or
 * one with its number while its mark still stands where it was in the body (`inPlace`), its words then edited.
 */
function retyped(
  mine: readonly FolderLine[],
  base: readonly BaseNote[],
  inPlace: ReadonlySet<string>,
): Map<FolderLine, BaseNote> {
  const held = new Set(mine.flatMap((l) => (l.kind === "attach" ? [] : [l.anchor])));
  const left = new Set(base.filter((n) => !held.has(n.paras[0] ?? "new")));
  const out = new Map<FolderLine, BaseNote>();
  for (const same of [
    (l: Block, n: BaseNote) => n.words !== "" && noteWords(l) === n.words,
    (l: Block, n: BaseNote) => ownMark(l) === n.mark && inPlace.has(n.mark),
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
 * The agent's notes.md with each line that is a note's typed again under its anchor, the lines after it its next
 * paragraphs in order; and with its mark on a note's first line that lacks the colon after it.
 */
function withAnchors(
  mine: readonly FolderLine[],
  base: readonly BaseNote[],
  notes: ReadonlyMap<FolderLine, BaseNote>,
): { readonly lines: readonly FolderLine[]; readonly restored: readonly FolderNote[] } {
  const first = new Map(base.map((n) => [n.paras[0], n.mark] as const));
  const held = new Set(mine.flatMap((l) => (l.kind === "attach" ? [] : [l.anchor])));
  const restored: FolderNote[] = [];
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
    return { ...l, anchor };
  });
  return { lines, restored };
}

/** The marks of the lines the parser refused (`parsed`) and of those under an anchor no note has, with their lines. */
function unreadMarks(
  mine: readonly FolderLine[],
  known: ReadonlySet<string>,
  parsed: readonly FolderProblem[],
): Map<string, LineAt> {
  const out = new Map<string, LineAt>();
  for (const { at, wrote } of parsed) {
    const m = /\[\^(e?)([0-9]+)\]/u.exec(wrote ?? "");
    if (at?.file === NOTES_FILE && m !== null)
      out.set(`⟦${m[1] === "e" ? "en" : "fn"} ${m[2] ?? ""}⟧`, at);
  }
  for (const l of mine) {
    const mark = ownMark(l);
    if (l.kind === "block" && mark !== null && l.anchor !== "new" && !known.has(l.anchor))
      out.set(mark, l.at);
  }
  return out;
}

const NONE: Marks = new Map();

/** Problems with the marks in their words as the line each is told on shows them. */
export const inTyped = (problems: readonly FolderProblem[], on: NoteNames["on"]): FolderProblem[] =>
  problems.map((p) => {
    const marks = p.at === null ? NONE : on(p.at);
    if (marks.size === 0) return p;
    const shows = new Map([...marks].map(([typed, reads]) => [atomText(reads), atomText(typed)]));
    const back = (text: string | null): string | null => text && remarked(text, shows);
    return { ...p, said: remarked(p.said, shows), wrote: back(p.wrote), instead: back(p.instead) };
  });

const bodyMarks = (now: Lines): Placed[] =>
  marksIn([...now].flatMap(([path, ls]) => (path === NOTES_FILE ? [] : ls)));

/** `now` as it stands where the folder has no notes.md, or one a save writes no note's words in (`editable`). */
export function nameNotes(
  view: BaseView,
  now: Lines,
  parsed: readonly FolderProblem[],
  editable: boolean,
): NoteNames {
  const mine = now.get(NOTES_FILE);
  const none = new Map<string, never>();
  if (!editable || mine === undefined)
    return { lines: now, on: () => NONE, unread: none, unsure: none, restored: [] };
  const base = baseNotes(view);
  const body = bodyMarks(now);
  const inPlace = new Set(
    base.flatMap(({ mark, placed: was }) =>
      body.some((m) => m.mark === mark && (m.after === was?.after || m.on === was?.on))
        ? [mark]
        : [],
    ),
  );
  const { lines: anchored, restored } = withAnchors(mine, base, retyped(mine, base, inPlace));
  const parted = partTwice(new Map([...now, [NOTES_FILE, anchored] as const]), base);
  const lines = parted.lines.get(NOTES_FILE) ?? anchored;
  const by = new Map<string, string>(base.map((n) => [n.paras[0] ?? "", n.mark] as const));
  const unread = unreadMarks(lines, new Set(by.keys()), parsed);
  const shown = lines.flatMap((l): Shown[] => {
    const mark = ownMark(l);
    if (l.kind !== "block" || mark === null) return [];
    if (l.anchor === "new") return [{ line: l, mark, base: null }];
    const of = by.get(l.anchor);
    return of === undefined ? [] : [{ line: l, mark, base: of }];
  });
  const read = readMarks(bodyMarks(parted.lines), base, shown, new Set(unread.keys()));
  const own = new Map(
    shown.flatMap((s) => {
      const reads = read.shown.get(s) ?? s.mark;
      return reads === s.mark ? [] : [[s.line.at.line, new Map([[s.mark, reads]])] as const];
    }),
  );
  const reads = (at: LineAt): Marks =>
    at.file === NOTES_FILE ? (own.get(at.line) ?? NONE) : read.body;
  const on = (at: LineAt): Marks => {
    const free = parted.on.get(lineKey(at));
    return free === undefined ? reads(at) : new Map([...reads(at), free]);
  };
  const named = new Map(
    [...parted.lines].map(([p, ls]) => [p, ls.map((l) => withMarks(l, reads(l.at)))] as const),
  );
  return { lines: named, on, unread, unsure: read.unsure, restored };
}
