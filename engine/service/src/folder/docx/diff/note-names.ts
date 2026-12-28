// Which note each [^N] of the agent's folder names. A note is its notes.md line, {anchor} [^N]: words, and Word numbers
// notes itself, so an N typed otherwise there or in the body names the same note: here every mark is given the number
// its note has in the base, and a new note's a number no note has, before the lines are compared (note-readings.ts).
// A notes.md line typed again without its {anchor} takes it back (note-retyped.ts).
import type { InlineToken } from "@agentic-office/contracts";
import type {
  FolderLine,
  FolderNote,
  FolderProblem,
  LineAt,
} from "@agentic-office/contracts/folder";
import { atomText } from "@agentic-office/contracts/marks";
import { remarked } from "../note-marks.ts";
import { NOTES_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import { mapped } from "./line.ts";
import { mapLeaves } from "./leaves.ts";
import { baseNotes, marksIn, ownMark, readMarks, type Shown } from "./note-readings.ts";
import { withAnchors } from "./note-retyped.ts";
import { lineKey, partTwice } from "./note-twice.ts";

type Lines = ReadonlyMap<string, readonly FolderLine[]>;
type Marks = ReadonlyMap<string, string>;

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
  const has = (ts: readonly InlineToken[]): boolean => ts.some((t) => (t.t === "link" ? has(t.children) : t.t === "atom" && marks.has(t.token)));
  if (marks.size === 0 || !(l.kind === "block" ? has(l.text) : l.kind === "row" && l.cells.flat().some(has))) return l;
  if (l.kind === "block") return { ...l, text: mapLeaves(l.text, to) };
  return l.kind === "row" ? { ...l, cells: l.cells.map((c) => c.map((p) => mapLeaves(p, to))) } : l;
}

/**
 * The marks of the lines the parser refused (`parsed`), as typed and as the anchors on them have them (`known`), and of
 * those under an anchor no note has, with their lines.
 */
function unreadMarks(
  mine: readonly FolderLine[],
  known: Marks,
  parsed: readonly FolderProblem[],
): Map<string, LineAt> {
  const out = new Map<string, LineAt>();
  for (const { at, wrote } of parsed) {
    if (at?.file !== NOTES_FILE) continue;
    const m = /\[\^(e?)([0-9]+)\]/u.exec(wrote ?? "");
    if (m !== null) out.set(`⟦${m[1] === "e" ? "en" : "fn"} ${m[2] ?? ""}⟧`, at);
    for (const [, a = ""] of (wrote ?? "").matchAll(/\{([0-9a-z]{6})\}/gu)) {
      const mark = known.get(a);
      if (mark !== undefined) out.set(mark, at);
    }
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

const bodyOf = (now: Lines): FolderLine[] =>
  [...now].flatMap(([path, ls]) => (path === NOTES_FILE ? [] : ls));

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
  const { lines: anchored, restored } = withAnchors(mine, base, bodyOf(now));
  const parted = partTwice(new Map([...now, [NOTES_FILE, anchored] as const]), base);
  const lines = parted.lines.get(NOTES_FILE) ?? anchored;
  const by = new Map<string, string>(base.map((n) => [n.paras[0] ?? "", n.mark] as const));
  const unread = unreadMarks(lines, by, parsed);
  const shown = lines.flatMap((l): Shown[] => {
    const mark = ownMark(l);
    if (l.kind !== "block" || mark === null) return [];
    if (l.anchor === "new") return [{ line: l, mark, base: null }];
    const of = by.get(l.anchor);
    return of === undefined ? [] : [{ line: l, mark, base: of }];
  });
  const read = readMarks(marksIn(bodyOf(parted.lines)), base, shown, new Set(unread.keys()));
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
    [...parted.lines].map(([p, ls]) => [p, mapped(ls, (l) => withMarks(l, reads(l.at)))] as const),
  );
  return { lines: named, on, unread, unsure: read.unsure, restored };
}
