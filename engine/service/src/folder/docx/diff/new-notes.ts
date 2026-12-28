// New notes, and notes deleted in notes.md. A new note is [^N], or [^eN] for an endnote, typed right after words of a
// body line or of a table row's cell, N a number no note of its kind has, and a line [^N]: its words in notes.md, which
// the agent makes where the folder has none; a new line after it written [^N] words is its next paragraph. Each becomes
// insert_note once the save's text is written: on a paired line's block or cell paragraph, or on a new one's by its
// pending "@j" (walk.ts) or "@r0c1" (madeCellNotes). A note whose notes.md lines are all deleted goes as a body line's
// object goes: its [^n] is taken out of the line that holds it, so the text diff deletes its reference, and the note
// with it.
import type { InlineToken } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { FolderLine, LineAt } from "@agentic-office/contracts/folder";
import { atomText, tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId, InsertNote, NewBlock } from "@agentic-office/types";
import { occurrences } from "../../../core/projection/span.ts";
import { NOTES_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import { leaves, mapLeaves } from "./leaves.ts";
import { blockText, lineText, type RowLine } from "./line.ts";
import { newLinks } from "./links.ts";
import { withMarks, type NoteNames } from "./note-names.ts";
import { newNoteTakes } from "./note-readings.ts";
import { problem, type Refusal } from "./problems.ts";
import type { CellNotes, Entry, NoteRef, Seq, Sink } from "./seq.ts";

interface NewNote {
  readonly kind: "fn" | "en";
  /** The notes.md lines that write it, its first paragraph's first. */
  readonly at: LineAt[];
  readonly blocks: NewBlock[];
  /** Why its words cannot be written as typed; null when they can. */
  refused: Refusal | null;
}

export interface NotesRead {
  /** The new notes notes.md writes, by their reference's token, "⟦fn 3⟧". */
  readonly fresh: ReadonlyMap<string, NewNote>;
  /** The notes.md lines that write a new note, as "file:line". */
  readonly lines: ReadonlySet<string>;
  /** The reference tokens of notes whose notes.md lines are all deleted. */
  readonly dropped: ReadonlySet<string>;
  /** Marks a save cannot settle: their note's line is refused, or deleted while another note has no mark (note-names.ts). */
  readonly unread: NoteNames["unread"];
  readonly unsure: NoteNames["unsure"];
  /** Each refused notes.md line with a line that holds its mark, which waits with it. */
  readonly waits: (readonly [LineAt, LineAt])[];
}

const NOTE = /^⟦(fn|en) [0-9]+⟧$/u;
const lineKey = (at: LineAt): string => `${at.file}:${at.line}`;
const own = (l: FolderLine): string | null => {
  const first = l.kind === "block" ? l.text[0] : undefined;
  return first?.t === "atom" && first.atom === "note_ref" && NOTE.test(first.token)
    ? first.token
    : null;
};

const PLAIN: Refusal = {
  code: "not_expressible",
  capability: "format_change",
  said: "A new note's words are written plain: take off its marks and objects, and say in your reply what they were.",
};
/** A new note line's words and links, or why they cannot be written: insert_note writes no marks. */
function wordsOf(typed: readonly InlineToken[]): NewBlock | Refusal {
  const [first, ...rest] = typed;
  // The space after the note's mark is the core's.
  const text = first?.t === "text" ? [{ ...first, text: first.text.replace(/^ /u, "") }, ...rest] : typed;
  if (!newNoteTakes(text)) return PLAIN;
  const links = newLinks(text);
  return { text: tokensMatchText(text), ...(links.length === 0 ? {} : { links }) };
}

/** The new notes of the agent's notes.md, and the notes it deleted. `editable`: notes.md takes a note's words. */
export function readNotes(
  view: BaseView,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  editable: boolean,
  { unread, unsure }: Pick<NoteNames, "unread" | "unsure">,
): NotesRead {
  const fresh = new Map<string, NewNote>();
  const lines = new Set<string>();
  const dropped = new Set<string>();
  const waits: NotesRead["waits"] = [];
  const mine = now.get(NOTES_FILE);
  if (!editable || mine === undefined) return { fresh, lines, dropped, unread, unsure, waits };
  const base = view.groups.get(NOTES_FILE) ?? [];
  const known = new Set(base.flatMap((e) => own(e.line) ?? []));
  const kept = new Set(mine.flatMap((l) => (l.kind === "attach" ? [] : [l.anchor])));
  for (const e of base) {
    const token = own(e.line);
    if (token !== null && !kept.has(e.anchor) && !unread.has(token)) dropped.add(token);
  }
  let open: NewNote | null = null;
  for (const l of mine) {
    if (l.kind === "attach") continue;
    const token = l.anchor === "new" ? own(l) : null;
    const note = token === null || known.has(token) || fresh.has(token) ? null : token;
    if (l.anchor !== "new" || l.kind !== "block" || (note === null && token !== null)) {
      open = null;
      continue;
    }
    const kind = note?.startsWith("⟦en") === true ? "en" : "fn";
    const into: NewNote | null = note === null ? open : { kind, at: [], blocks: [], refused: null };
    if (into === null) continue;
    if (note !== null) fresh.set(note, into);
    open = into;
    into.at.push(l.at);
    lines.add(lineKey(l.at));
    const words = wordsOf(note === null ? l.text : l.text.slice(1));
    if ("said" in words) into.refused ??= words;
    else into.blocks.push(words);
  }
  return { fresh, lines, dropped, unread, unsure, waits };
}

const isNote = (t: InlineToken, tokens: ReadonlySet<string>): boolean =>
  t.t === "atom" && t.atom === "note_ref" && tokens.has(t.token);

/** A text without the marks of these notes. */
const without = (ts: readonly InlineToken[], notes: ReadonlySet<string>): InlineToken[] =>
  mapLeaves(ts, (t) => (isNote(t, notes) ? null : t));

/**
 * Where insert_note puts a reference written after `before`: the words since the last object before it, or all of
 * `before` where an object ends it, and which of their hits in `text` ends there. null: no words come before it.
 */
function placeOf(before: string, text: string): Pick<InsertNote, "expect" | "occurrence"> | null {
  const cut = before.lastIndexOf("⟧") + 1;
  const words = before.slice(cut).trim() === "" ? before : before.slice(cut);
  if (words.trim() === "") return null;
  const [b, t, w] = [before, text, words].map((x) => foldMap(x).folded) as [string, string, string];
  const hits = occurrences(t, w);
  const k = hits.findIndex((at) => at + w.length === b.length);
  return hits.length <= 1 ? { expect: words } : { expect: words, occurrence: k + 1 };
}

const FIRST: Refusal = {
  code: "not_expressible",
  capability: null,
  said: "A note's [^N] goes right after the words it is on, not at a line's start.",
};
const TWICE: Refusal = {
  code: "not_expressible",
  capability: null,
  said: "A note has one reference: this [^N] stands in another line too. Keep one, and write a second note for the other place.",
};
const unread = (said: string): Refusal => ({
  code: "not_expressible",
  capability: null,
  said: `This line's new note was not written: its line in notes.md was refused. ${said}`,
});

/**
 * Each body line's new notes read off it, in its entry's `notes`, and the [^n] of each note deleted in notes.md
 * taken out of the line that holds it. A line whose new note cannot be written is refused whole. `used`: the new notes a
 * line refers to and that line, a refused line's too, which unreferenced() then leaves alone.
 */
export function readNoteRefs(
  seq: Seq,
  read: NotesRead,
  used: Map<string, LineAt>,
  out: Sink,
): void {
  if (seq.group === NOTES_FILE) {
    const kept = seq.entries.filter((e) => !read.lines.has(lineKey(e.line.at)));
    seq.entries.splice(0, seq.entries.length, ...kept);
    return;
  }
  // Word holds notes in the body only (core/constructs/note.ts): a header's [^N] stays an object the save refuses.
  if (seq.group !== "body") return;
  if (read.fresh.size + read.dropped.size + read.unread.size + read.unsure.size === 0) return;
  const fresh = new Set(read.fresh.keys());
  for (const e of seq.entries) {
    const text = e.line.kind === "block" ? e.line.text : e.line.kind === "row" ? e.line.cells.flat(2) : [];
    const tokens = leaves(text).filter((t) => isNote(t, fresh));
    const seen = new Set(used.keys());
    for (const t of tokens)
      if (t.t === "atom" && !used.has(t.token)) used.set(t.token, e.line.at);
    if (e.refused || unsettled(e, read, out)) continue;
    dropRefs(e, read.dropped);
    if (tokens.length === 0) continue;
    const refused = e.line.kind === "row" ? readCells(e, e.line, fresh, read, seen) : readLine(e, fresh, read, seen);
    if (refused === null) continue;
    const { line } = e;
    const wrote = line.kind === "block" ? blockText(line.anchor === "new" ? null : line.anchor, line) : lineText(line);
    out.problems.push(problem(refused, line.at, wrote, null));
    e.refused = true;
  }
}

/** The new notes of a text line, read off it, or why one cannot be written. */
function readLine(e: Entry, fresh: ReadonlySet<string>, read: NotesRead, seen: Set<string>): Refusal | null {
  if (e.line.kind !== "block") return null;
  const refs = refsOf(e.line.text, fresh, read, seen);
  if ("said" in refs) return refs;
  e.line = { ...e.line, text: without(e.line.text, fresh) };
  e.notes = refs;
  return null;
}

/** The new notes of a row line's cells, read off their paragraphs, or why one cannot be written. */
function readCells(
  e: Entry,
  line: RowLine,
  fresh: ReadonlySet<string>,
  read: NotesRead,
  seen: Set<string>,
): Refusal | null {
  const notes: CellNotes[] = [];
  for (const [cell, paras] of line.cells.entries())
    for (const [para, text] of paras.entries()) {
      const refs = refsOf(text, fresh, read, seen);
      if ("said" in refs) return refs;
      if (refs.length > 0) notes.push({ cell, para, refs });
    }
  e.line = { ...line, cells: line.cells.map((c) => c.map((p) => without(p, fresh))) };
  e.cellNotes = notes;
  return null;
}

const tokensOf = (l: FolderLine | undefined): string[] =>
  leaves(l?.kind === "block" ? l.text : l?.kind === "row" ? l.cells.flat(2) : []).flatMap((t) =>
    t.t === "atom" && t.atom === "note_ref" ? [t.token] : [],
  );

const unsureSaid = (mark: string, left: readonly string[]): Refusal => ({
  code: "not_expressible",
  capability: null,
  said: `${mark}'s line in notes.md is deleted, and ${left.map(atomText).join(" and ")} there ${left.length === 1 ? "has" : "have"} no mark in the body. Notes number themselves, so a mark keeps the number notes.md shows for its note: write that number here, or take ${mark} out of this line to delete its note.`,
});

/**
 * Whether the line holds a mark the save cannot settle, which it is then refused for: one given to it whose notes.md
 * line is refused, which it waits with, or a deleted note's where another note has lost its mark.
 */
function unsettled(e: Entry, read: NotesRead, out: Sink): boolean {
  const marks = tokensOf(e.line);
  const had = new Set(tokensOf(e.base?.line));
  const waits = marks.flatMap((t) => (had.has(t) ? [] : (read.unread.get(t) ?? [])));
  read.waits.push(...waits.map((at) => [at, e.line.at] as const));
  const unsure = marks.find((t) => read.unsure.has(t));
  if (unsure !== undefined) {
    const left = read.unsure.get(unsure) ?? [];
    const said = unsureSaid(atomText(unsure), left);
    const instead =
      left.length === 1 ? lineText(withMarks(e.line, new Map([[unsure, left[0] ?? unsure]]))) : null;
    out.problems.push(problem(said, e.line.at, lineText(e.line), instead));
  }
  e.refused ||= waits.length > 0 || unsure !== undefined;
  return e.refused;
}

/** The line with the deleted notes' references taken out of its words, a row line's cells too. */
function dropRefs(e: Entry, dropped: ReadonlySet<string>): void {
  if (dropped.size === 0) return;
  const line = e.line;
  const keep = (ts: readonly InlineToken[]): InlineToken[] => without(ts, dropped);
  if (line.kind === "block" && leaves(line.text).some((t) => isNote(t, dropped)))
    e.line = { ...line, text: keep(line.text) };
  if (line.kind === "row" && leaves(line.cells.flat(2)).some((t) => isNote(t, dropped)))
    e.line = { ...line, cells: line.cells.map((c) => c.map(keep)) };
}

/** A line's new notes, in order, or the refusal of the first that cannot be written. `seen`: notes referred to before. */
function refsOf(
  text: readonly InlineToken[],
  fresh: ReadonlySet<string>,
  read: NotesRead,
  seen: Set<string>,
): NoteRef[] | Refusal {
  const all = leaves(text);
  const words = all.filter((t) => !isNote(t, fresh));
  const whole = tokensMatchText(words);
  const refs: NoteRef[] = [];
  let before = 0;
  for (const t of all) {
    const note = t.t === "atom" && isNote(t, fresh) ? read.fresh.get(t.token) : undefined;
    if (t.t !== "atom" || note === undefined) {
      before += 1;
      continue;
    }
    if (note.refused !== null) return unread(note.refused.said);
    if (seen.has(t.token)) return TWICE;
    seen.add(t.token);
    const place = placeOf(tokensMatchText(words.slice(0, before)), whole);
    if (place === null) return FIRST;
    refs.push({ kind: note.kind, ...place, blocks: note.blocks });
  }
  return refs;
}

/** insert_note for each new note of a line, on its block or the pending block a new line makes. */
export const noteOps = (refs: readonly NoteRef[] | undefined, anchor: AnchorId): InsertNote[] =>
  (refs ?? []).map((r) => ({
    op: "insert_note",
    anchor,
    expect: r.expect,
    ...(r.occurrence === undefined ? {} : { occurrence: r.occurrence }),
    kind: r.kind,
    blocks: r.blocks,
  }));

/** Each new note no body line refers to, and each whose words cannot be written: told on its first line in notes.md. */
export function unreferenced(
  read: NotesRead,
  used: ReadonlyMap<string, LineAt>,
  out: Sink,
): void {
  for (const [token, note] of read.fresh) {
    const mark = atomText(token);
    const said = used.has(token)
      ? note.refused?.said
      : `${mark} is in no line of the body, so its note was not written: type ${mark} right after the words it is on.`;
    if (said === undefined || note.at[0] === undefined) continue;
    const refusal: Refusal = { code: "not_expressible", capability: null, said };
    out.problems.push(problem(refusal, note.at[0], null, null));
  }
}
