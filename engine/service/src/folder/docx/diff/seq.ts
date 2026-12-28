// The lines of a sequence in file order, each with the base block its anchor names, and the anchor checks.
import type { FolderLine, FolderNote, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import {
  nearestIssued,
  type AnchorId,
  type InsertNote,
  type NewStory,
} from "@agentic-office/types";
import { readFolderFile } from "./read.ts";
import { NOTES_FILE } from "../parse/file.ts";
import { END_LINE, noAnchor } from "../parse/line.ts";
import type { Anchored, BaseEntry, BaseView } from "./base.ts";
import { tableFaceChanged } from "./faces.ts";
import type { ListKind } from "./lists.ts";
import { lineText } from "./line.ts";
import { partEntry } from "./moved-part.ts";
import { placementOf } from "./placements.ts";
import type { LineLook } from "./looks.ts";
import { problem } from "./problems.ts";
import { insteadOf, kindProblem, rowFromLine } from "./kinds.ts";
import { countNote, givenBy, withHeader } from "./table-tag.ts";

export interface Entry {
  /** The line as the save reads it: "1. " and a typed label on a line that becomes a list item are read off (lists.ts). */
  line: Anchored;
  /** The base block the line is: null for a new line, or one whose block the anchor checks could not take. */
  base: BaseEntry | null;
  /** The anchor checks refused the line: no change comes from it, and its block is not taken for deleted. */
  refused: boolean;
  /** A moved line turned into a new one, which no dropped anchor is paired with. */
  moved: boolean;
  /** The line is `base`'s by its words alone: it was typed again with no anchor (typed-again.ts). */
  again?: true;
  /** A moved row's line that stands where it did, written again with its cells merged (row-spans.ts remakeMerged). */
  remade?: true;
  /** A moved line's block, whose list and look its new block takes (walk.ts). */
  from?: BaseEntry;
  /** An item line's kind as written: "1. " or a typed number is a numbered item, any other a bulleted one. */
  kind?: ListKind;
  /** The number typed on a numbered item line, "a)", which a new list it starts is numbered as (lists.ts typedForm). */
  numbers?: string | undefined;
  /** The number typed on an item line as written, "1." too: whether it goes on from the item above (list-plan.ts). */
  typed?: string;
  /** An item whose line typed a number in another form than its list's: it leaves that list for one in its form. */
  reform?: boolean;
  /** Such an item written "- ⟨1.⟩", as the folder shows a numbered item, and not with a number typed before its words. */
  shown?: true;
  /** A new item line typed with a bullet sign after "- ": it lists as bullets, under a numbered item too (list-plan.ts). */
  bullet?: true;
  /** A new row's cells whose words take their state's look (states.ts), as NewBlock.cellsLike. */
  cellsLike?: readonly (AnchorId | "plain" | null)[];
  /** A moved line the save refused: its block stays where the base has it, not where this line stands. */
  away?: boolean;
  /** The look words read off the line (looks.ts). */
  look?: LineLook;
  /** The line was the very one its block had when a table's were read off it: they ask for nothing. */
  readOwn?: boolean;
  /**
   * A line of a table moved whole: the unmoved paragraph it goes beside (table-moved.ts), or its new table (replace.ts);
   * or a line whose paragraph goes to its place as it stands (moved-as-is.ts).
   */
  relocated?: { readonly after: AnchorId | null; readonly before: AnchorId | null };
  /** Where a row goes among the rows of its table as it stands (row-moved.ts). */
  rowTo?: NonNullable<Entry["relocated"]>;
  /** A header-footer.md line of a header or footer its section draws none of, which the save makes (made.ts). */
  made?: NewPlace;
  /** The new notes read off the line (new-notes.ts): each one's words it follows and its paragraphs. */
  notes?: readonly NoteRef[];
  /** The new notes read off a row line, each cell paragraph's. */
  cellNotes?: readonly CellNotes[];
  /**
   * A new line a clause number made a line of a multi-level list (outline.ts): its list, its level from 1, the number
   * typed, which a level the joined list lacks numbers in (SetList.form), and the level its "- " was typed at.
   */
  outline?: {
    readonly plan: OutlinePlan;
    readonly level: number;
    readonly form: string;
    readonly typed?: number;
  };
  /**
   * A new line numbered by hand between a list's items, "47A.": the entry of the item ⟨47.⟩ it stands under, whose list
   * it is made in and then leaves with the list's indent (lettered.ts), and its letters.
   */
  lettered?: { readonly after: number; readonly letters: string };
}
/** Whether an entry's line is the very one its block had: it asks for nothing by itself. */
export const isOwn = (e: Entry): boolean => e.base !== null && e.line === e.base.line;

/** Whether every line stands for a block and every block of the document has its line: none is new, none is missing. */
export const isWhole = (view: BaseView, seq: Seq): boolean =>
  seq.entries.length === (view.groups.get(seq.group) ?? []).length && seq.entries.every((e) => e.base !== null);

/** A header or footer a save gives a section, from 1, as a new line's [section N · first-page header] names it. */
export interface NewPlace {
  readonly section: number;
  readonly story: NewStory;
}
/**
 * How a line of an outline takes its list (outline.ts): the list of a line the document has, of a new heading of its
 * run (that line's entry), the new list it starts in the forms typed at each level, or the new list the run's first
 * line starts (that line's entry).
 */
export type OutlinePlan =
  | { readonly join: AnchorId }
  | { readonly joinNew: number }
  | { readonly start: "number"; readonly outline: readonly string[] }
  | { readonly after: number };
/** A new note's reference in a line: the words it goes after, as insert_note names words, and the note's paragraphs. */
export type NoteRef = Pick<InsertNote, "kind" | "expect" | "occurrence" | "blocks">;
/** The new notes of one paragraph of a row line's cell, by the cell's grid place and the paragraph's, from 0. */
export interface CellNotes {
  readonly cell: number;
  readonly para: number;
  readonly refs: readonly NoteRef[];
}
export interface Seq {
  readonly group: string;
  readonly entries: Entry[];
  /** The ↳ lines; a new comment's words are typed in the document's quotes before the diff (quotes.ts). */
  readonly attach: Extract<FolderLine, { kind: "attach" }>[];
  /** Base blocks a move takes from their place. */
  readonly movedAway: Set<AnchorId>;
  /** Base blocks a refused line is or names: a mistyped anchor's nearest, each anchor a line the parser refused holds. */
  readonly spared: Set<AnchorId>;
  /** The lines the parser refused, by "file:line": a ↳ line of one is there still, and does nothing. */
  readonly refusedAt: ReadonlySet<string>;
  /** The ↳ lines, as "file:line", that a moved line's insert writes (attach.ts carried). */
  readonly carried: Set<string>;
  /** The body's last line, ⟦end of the document⟧, which holds the last section's page setup and no block. */
  readonly end?: Extract<FolderLine, { kind: "fixed" }>;
}
export interface Sink {
  readonly problems: FolderProblem[];
  readonly notes: FolderNote[];
  /** Lines saved together or not at all. */
  readonly joined: (readonly LineAt[])[];
  /** Each block moved into a table, and its row's line: saved together or not at all. */
  readonly follows: [AnchorId, LineAt][];
}

/**
 * The sequence's lines in file order. `parsed`: the parser's problems; a line one names is refused already, and
 * the block a line it dropped starts with is not taken for deleted, since the line is still there. `taken`: the blocks
 * a reject of the save takes out, whose lines are gone for that (undone-lines.ts).
 */
export function seqOf(
  view: BaseView,
  group: string,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  parsed: readonly FolderProblem[],
  taken: ReadonlySet<AnchorId> = new Set(),
): Seq {
  const entries: Entry[] = [];
  const attach: Extract<FolderLine, { kind: "attach" }>[] = [];
  const refusedAt = new Set(
    parsed.flatMap((p) => (p.at === null ? [] : [`${p.at.file}:${p.at.line}`])),
  );
  const spared = new Set([
    ...taken,
    ...parsed.flatMap((p) =>
      [...(p.wrote ?? "").matchAll(/\{([0-9a-z]{6})\}/gu)].flatMap((m) =>
        view.entries.has(m[1] as AnchorId) ? [m[1] as AnchorId] : [],
      ),
    ),
  ]);
  let end: Seq["end"];
  for (const f of view.files.get(group) ?? []) {
    const lines = now.get(f.path) ?? readFolderFile(f, f.text).lines;
    for (const line of lines) {
      const refused = refusedAt.size > 0 && refusedAt.has(`${line.at.file}:${line.at.line}`);
      if (line.kind === "attach") attach.push(line);
      else if (line.kind === "fixed" && line.raw === END_LINE) end = line;
      else entries.push({ line, base: null, refused, moved: false });
    }
  }
  const seq = {
    group,
    entries,
    attach,
    movedAway: new Set<AnchorId>(),
    spared,
    refusedAt,
    carried: new Set<string>(),
  };
  return end === undefined ? seq : { ...seq, end };
}

export const withoutAt = (l: FolderLine): string => JSON.stringify({ ...l, at: null });

/** What a line of this file is written with where its words come from another: the [ ] of the header it stands in. */
function placeAt(view: BaseView, seq: Seq, e: Entry): string {
  const k = seq.entries.indexOf(e);
  const near = [...seq.entries.slice(0, k).reverse(), ...seq.entries.slice(k + 1)];
  for (const { line } of near) {
    const b = line.anchor === "new" ? undefined : view.entries.get(line.anchor);
    if (b?.group === seq.group && b.line.kind === "block") {
      const place = placementOf(b.line.meta);
      return place === null ? "" : `[${place}] `;
    }
  }
  return "";
}

/** Why a line cannot take an anchor of a paragraph that is elsewhere, and what to write; null for one no paragraph has. */
function elsewhere(
  view: BaseView,
  seq: Seq,
  e: Entry,
  anchor: AnchorId,
): { readonly said: string; readonly instead: string } | null {
  if (e.line.kind !== "block" || seq.group === NOTES_FILE) return null;
  const words = lineText(e.line).slice(anchor.length + 2).trimStart();
  const held = inRow(seq, anchor)?.line.at;
  if (held !== undefined)
    return {
      said: `{${anchor}} is still in its table row, on line ${held.line}. An anchor names one paragraph: keep it there and write this line with no anchor, or take it out of the row to move it here.`,
      instead: words,
    };
  const from = view.entries.get(anchor) ?? partEntry(view, anchor);
  if (from === null || from.group === seq.group) return null;
  const place = placeAt(view, seq, e);
  const as = place === "" ? "" : `${place.trimEnd()} and `;
  return {
    said: `{${anchor}} is a paragraph of ${from.line.at.file}, and a save moves none to another file: write this line with ${as}no anchor.`,
    instead: `${place}${words}`,
  };
}

function unknown(view: BaseView, seq: Seq, e: Entry, anchor: AnchorId, out: Sink): void {
  e.refused = true;
  const wrote = lineText(e.line);
  const refuse = (said: string, instead: string | null): void => {
    const why = { code: "anchor_unknown", capability: null, said } as const;
    out.problems.push(problem(why, e.line.at, wrote, instead));
  };
  const known = elsewhere(view, seq, e, anchor);
  if (known !== null) return refuse(known.said, known.instead);
  const issued = new Set((view.groups.get(seq.group) ?? []).map((b) => b.anchor));
  const near = nearestIssued(anchor, issued, 1)[0];
  const row = e.line.kind === "row";
  const note = seq.group === NOTES_FILE;
  const none = row
    ? " A new row is written with no anchor, as | cell | cell |."
    : note
      ? " A new note's line has none."
      : near === undefined
        ? ` ${noAnchor(anchor)}`
        : "";
  const said = `{${anchor}} is not an anchor of ${seq.group === "body" ? "the body" : seq.group}.${none}`;
  const rest = wrote.slice(anchor.length + 2);
  refuse(said, near !== undefined ? `{${near}}${rest}` : row || note ? rest.trimStart() : null);
  if (near !== undefined) seq.spared.add(near);
}

/** Whether a row's line of the agent's still has this paragraph in a cell. */
const inRow = (seq: Seq, anchor: AnchorId): Entry | undefined =>
  seq.entries.find((e) => e.line.kind === "row" && (e.line.ids ?? []).flat().includes(anchor));

/** The cell paragraph a line of its own names, taken out of its row: moves.ts moves it as a line of the body. */
function outOfCell(view: BaseView, seq: Seq, e: Entry, anchor: AnchorId): BaseEntry | undefined {
  if (e.refused || e.line.kind !== "block" || inRow(seq, anchor) !== undefined) return undefined;
  return partEntry(view, anchor) ?? undefined;
}

/** The anchor checks: each anchored line paired with its block, or refused with the nearest issued anchor. */
export function checkAnchors(view: BaseView, seq: Seq, out: Sink): void {
  const first = new Map<AnchorId, Entry>();
  const twice = new Map<AnchorId, Entry[]>();
  const paired = (b: BaseEntry, e: Entry): void => {
    const had = first.get(b.anchor);
    if (had === undefined) first.set(b.anchor, e);
    else twice.set(b.anchor, [...(twice.get(b.anchor) ?? [had]), e]);
  };
  for (const e of seq.entries) {
    if (e.line.anchor === "new") continue;
    const b = view.entries.get(e.line.anchor) ?? outOfCell(view, seq, e, e.line.anchor);
    const known = b !== undefined && b.group === seq.group;
    if (e.refused) {
      // The parser refused the line: its block stays, and its problem is the parser's.
      if (known) e.base = b;
      continue;
    }
    if (known && e.line === b.line) {
      e.base = b;
      paired(b, e);
      continue;
    }
    if (!known) {
      unknown(view, seq, e, e.line.anchor, out);
      continue;
    }
    if (rowFromLine(b, e.line)) {
      // A paragraph's line written as a row line is a row of a new table in its place: the paragraph goes.
      e.moved = true;
      seq.movedAway.add(b.anchor);
      out.notes.push({ note: "row_from_line", at: e.line.at });
      continue;
    }
    e.base = b;
    const given = givenBy(view, seq.entries, e);
    const wrong = kindProblem(b, e.line, given);
    if (wrong !== null) {
      out.problems.push(problem(wrong, e.line.at, lineText(e.line), insteadOf(b, e.line, given)));
      e.refused = true;
    } else if (b.block.kind === "table") {
      if (tableFaceChanged(e.line, b.line))
        out.notes.push({ note: "table_face_kept", at: e.line.at });
      const count = countNote(e, given);
      if (count !== null) out.notes.push(count);
      e.line = withHeader(b.line, e.line, given);
    }
    paired(b, e);
  }
  // In the order their first lines stand in.
  const order = new Map(twice.size < 2 ? [] : [...first.keys()].map((a, k) => [a, k] as const));
  for (const [anchor, lines] of [...twice].sort(([a], [b]) => (order.get(a) ?? 0) - (order.get(b) ?? 0))) {
    const equal = lines.filter(
      (e) => e.base !== null && withoutAt(e.line) === withoutAt(e.base.line),
    );
    const keeper = equal.length === 1 ? equal[0] : lines[0];
    for (const e of lines) {
      if (e === keeper) continue;
      e.base = null;
      if (equal.length === 1) {
        out.notes.push({ note: "anchor_twice_repaired", at: e.line.at });
        continue;
      }
      // Lines of two body files are named with their files, as a line of another file is no line of this one.
      const apart = lines.some((x) => x.line.at.file !== e.line.at.file);
      const all = apart
        ? `${lines.map((x) => `${x.line.at.file} line ${x.line.at.line}`).join(" and ")}`
        : `lines ${lines.map((x) => x.line.at.line).join(" and ")}`;
      const said = `{${anchor}} stands on ${all}. An anchor names one paragraph: keep it on one line and write the others with no anchor.`;
      const wrote = lineText(e.line);
      out.problems.push(
        problem(
          { code: "anchor_twice", capability: null, said },
          e.line.at,
          wrote,
          wrote.slice(anchor.length + 3),
        ),
      );
      e.refused = true;
    }
  }
}
