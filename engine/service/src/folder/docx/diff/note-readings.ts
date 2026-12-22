// How the agent's note marks read: by the numbers its notes.md shows, by the numbers the notes had, or, where only the
// body was numbered anew, by the words each mark comes after. The first of these is taken that gives each mark one
// note and leaves no mark and no note over; a mark no reading settles is told, never dropped.
import type { InlineToken } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { FolderLine } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { NOTES_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import { leaves } from "./leaves.ts";

type Block = Extract<FolderLine, { kind: "block" }>;

/** A mark in the body: its token, "⟦fn 3⟧", the last words before it, and its line's anchor. */
export interface Placed {
  readonly mark: string;
  readonly after: string;
  readonly on: AnchorId | "new";
}
/** A note of the base: its mark, its paragraphs' anchors, its first one's words, and where the body has its mark. */
export interface BaseNote {
  readonly mark: string;
  readonly paras: AnchorId[];
  readonly words: string;
  readonly placed: Placed | null;
}
/** A note's first line in the agent's notes.md: the mark it shows, and its note's in the base; null for a new note. */
export interface Shown {
  readonly line: Block;
  readonly mark: string;
  readonly base: string | null;
}

const isNote = (t: InlineToken | undefined): t is Extract<InlineToken, { t: "atom" }> =>
  t?.t === "atom" && t.atom === "note_ref" && /^⟦(?:fn|en) [0-9]+⟧$/u.test(t.token);

/** The mark a line of notes.md starts with: its note's own, on the note's first paragraph. */
export function ownMark(l: FolderLine): string | null {
  const first = l.kind === "block" ? l.text[0] : undefined;
  return isNote(first) ? first.token : null;
}

/** A text's words up to note mark `k` of its tokens, or all of them, folded, one space between two and no mark. */
export const wordsBefore = (ts: readonly InlineToken[], k: number = ts.length): string =>
  foldMap(tokensMatchText(leaves(ts.slice(0, k)).filter((x) => !isNote(x))))
    .folded.trim()
    .replace(/\s+/gu, " ");

const isPlain = (t: InlineToken): boolean => t.t === "text" && t.marks.length === 0;
/** A link's words as a new note takes them: their underline is the link's look. */
const isLink = (t: InlineToken): boolean =>
  t.t === "link" && t.children.every((c) => c.t === "text" && c.marks.every((m) => m === "u"));
/** Whether a new note can be written with these words: insert_note writes text and links, and no marks. */
export const newNoteTakes = (text: readonly InlineToken[]): boolean =>
  text.every((t) => isPlain(t) || isLink(t));

/** Each note mark of the body's lines, in order. */
export function marksIn(lines: readonly FolderLine[]): Placed[] {
  return lines.flatMap((l) => {
    const paras = l.kind === "block" ? [l.text] : l.kind === "row" ? l.cells.flat() : [];
    const on = l.kind === "attach" ? "new" : l.anchor;
    return paras.map(leaves).flatMap((ts) =>
      ts.flatMap((t, k) => {
        if (!isNote(t)) return [];
        const after = wordsBefore(ts, k).split(" ").slice(-2).join(" ");
        return [{ mark: t.token, after, on }];
      }),
    );
  });
}

/** The words of a note's line after its own mark. */
export const noteWords = (l: Block): string =>
  tokensMatchText(ownMark(l) === null ? l.text : l.text.slice(1)).trim();

export function baseNotes(view: BaseView): BaseNote[] {
  const body = marksIn([...view.entries.values()].filter((e) => e.group !== NOTES_FILE).map((e) => e.line));
  const out: BaseNote[] = [];
  for (const { line, anchor } of view.groups.get(NOTES_FILE) ?? []) {
    const mark = ownMark(line);
    if (mark === null) out.at(-1)?.paras.push(anchor);
    else if (line.kind === "block")
      out.push({
        mark,
        paras: [anchor],
        words: noteWords(line),
        placed: body.find((m) => m.mark === mark) ?? null,
      });
  }
  return out;
}

export interface MarksRead {
  /** The body's marks typed otherwise than the base numbers their notes, by the mark typed. */
  readonly body: ReadonlyMap<string, string>;
  /** Each shown note's mark as the save reads it: the base's, or a number no note has. */
  readonly shown: ReadonlyMap<Shown, string>;
  /** Marks whose notes are deleted in notes.md, each with the marks there that no mark of the body names. */
  readonly unsure: ReadonlyMap<string, readonly string[]>;
}

/** "fn" or "en": each kind numbers its own notes. */
const kindOf = (mark: string): string => mark.slice(1, 3);

type Reading = (m: Placed) => Shown | null;

/** Each shown note's mark: the base's, or a new note's as typed where the base has no note of that number. */
function numbersOf(body: readonly Placed[], base: readonly BaseNote[], shown: readonly Shown[]) {
  const had = new Set(base.map((n) => n.mark));
  const top = new Map<string, number>();
  for (const mark of [...body.map((m) => m.mark), ...had, ...shown.map((s) => s.mark)])
    top.set(kindOf(mark), Math.max(top.get(kindOf(mark)) ?? 0, Number(mark.slice(4, -1))));
  return new Map(
    shown.map((s) => {
      if (s.base !== null || !had.has(s.mark)) return [s, s.base ?? s.mark] as const;
      const kind = kindOf(s.mark);
      top.set(kind, (top.get(kind) ?? 0) + 1);
      return [s, `⟦${kind} ${top.get(kind) ?? 1}⟧`] as const;
    }),
  );
}

/** `unread`: the marks of the notes.md lines no save can read, which are left as typed. */
export function readMarks(
  all: readonly Placed[],
  base: readonly BaseNote[],
  shown: readonly Shown[],
  unread: ReadonlySet<string>,
): MarksRead {
  const only = <T>(xs: readonly T[]): T | null => (xs.length === 1 ? (xs[0] ?? null) : null);
  const own = (mark: string): Shown | null => shown.find((s) => s.base === mark) ?? null;
  const fresh = (mark: string): Shown | null =>
    only(shown.filter((s) => s.base === null && s.mark === mark));
  const noteAt = (m: Placed): BaseNote | null =>
    m.after === ""
      ? null
      : only(base.filter((n) => n.placed?.after === m.after && kindOf(n.mark) === kindOf(m.mark)));
  const asShown: Reading = (m) => {
    const on = shown.filter((s) => s.mark === m.mark);
    return only(on) ?? on.find((s) => s.base === m.mark) ?? own(m.mark);
  };
  const asNumbered: Reading = (m) => own(m.mark) ?? fresh(m.mark);
  const asPlaced: Reading = (m) => own(noteAt(m)?.mark ?? "") ?? fresh(m.mark) ?? asShown(m);

  const body = all.filter((m) => !unread.has(m.mark) || own(m.mark) !== null);
  const dropped = (m: Placed): boolean =>
    base.some((n) => n.mark === m.mark) && own(m.mark) === null;
  const inPlace = (m: Placed): boolean => noteAt(m)?.mark === m.mark;
  /** The notes the body names no more, though notes.md keeps their lines. */
  const left = (r: Reading): Shown[] => {
    const hit = new Set(body.map(r));
    return shown.filter(
      (s) => !hit.has(s) && base.some((n) => n.mark === s.base && n.placed !== null),
    );
  };
  const settles = (r: Reading): boolean => {
    const read = body.map(r);
    const hits = read.filter((s) => s !== null);
    if (new Set(hits).size < hits.length) return false;
    if (new Set(body.map((m) => m.mark)).size < body.length) return false;
    const over = body.filter((_, k) => read[k] === null);
    return over.every((m) => dropped(m) && (inPlace(m) || left(r).length === 0));
  };
  const reading = [asShown, asNumbered, asPlaced].find(settles);
  const read = reading ?? asShown;
  const numbers = numbersOf(all, base, shown);
  const out = new Map<string, string>();
  const unsure = new Map<string, readonly string[]>();
  for (const m of body) {
    const note = read(m);
    const reads = note === null ? undefined : numbers.get(note);
    if (reads !== undefined && reads !== m.mark && !out.has(m.mark)) out.set(m.mark, reads);
    const over = reading === undefined && note === null && dropped(m) && !inPlace(m) ? left(read) : [];
    if (over.length > 0) unsure.set(m.mark, over.map((s) => s.mark));
  }
  return { body: out, shown: numbers, unsure };
}
