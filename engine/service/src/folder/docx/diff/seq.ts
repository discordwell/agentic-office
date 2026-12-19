// A block off the spine is moved: a delete and an insert when an insert can rebuild it, else refused.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FolderLine, FolderNote, FolderProblem } from "@agentic-office/contracts/folder";
import { atomText } from "@agentic-office/contracts/marks";
import {
  nearestIssued,
  type AnchorId,
  type InsertNote,
  type NewStory,
} from "@agentic-office/types";
import { readFolderFile } from "./read.ts";
import { END_LINE } from "../parse/line.ts";
import type { Anchored, BaseEntry, BaseView } from "./base.ts";
import { FACTS } from "./block.ts";
import { tableFaceChanged } from "./faces.ts";
import type { ListKind } from "./lists.ts";
import { lineText } from "./line.ts";
import type { LineLook } from "./looks.ts";
import { problem } from "./problems.ts";
import { insteadOf, kindProblem, rowFromLine } from "./kinds.ts";
import { isNested } from "./nested.ts";

export { counted } from "./kinds.ts";
import { spineOf } from "./spine.ts";

export interface Entry {
  /** The line as the save reads it: "1. " and a typed label on a line that becomes a list item are read off (lists.ts). */
  line: Anchored;
  /** The base block the line is: null for a new line, or one whose block the anchor checks could not take. */
  base: BaseEntry | null;
  /** The anchor checks refused the line: no change comes from it, and its block is not taken for deleted. */
  refused: boolean;
  /** A moved line turned into a new one, which no dropped anchor is paired with. */
  moved: boolean;
  /** A moved line's block, whose list and look its new block takes (walk.ts). */
  from?: BaseEntry;
  /** An item line's kind as written: "1. " or a typed number is a numbered item, any other a bulleted one. */
  kind?: ListKind;
  /** The number typed on a numbered item line, "a)", which a new list it starts is numbered as (lists.ts typedForm). */
  numbers?: string | undefined;
  /** The number typed on an item line as written, "1." too: whether it goes on from the item above (like.ts). */
  typed?: string;
  /** An item whose line typed a number in another form than its list's: it leaves that list for one in its form. */
  reform?: boolean;
  /** A moved line the save refused: its block stays where the base has it, not where this line stands. */
  away?: boolean;
  /** The look words read off the line (looks.ts). */
  look?: LineLook;
  /** A line of a table moved whole: the unmoved paragraph its new table goes beside (replace.ts). */
  relocated?: { readonly after: AnchorId | null; readonly before: AnchorId | null };
  /** A header-footer.md line of a header or footer its section draws none of, which the save makes (made.ts). */
  made?: NewPlace;
  /** The new notes read off the line (new-notes.ts): each one's words it follows and its paragraphs. */
  notes?: readonly NoteRef[];
  /**
   * A new line a clause number made a line of a multi-level list (outline.ts): its list, its level from 1, and the
   * number typed, which a level the joined list lacks numbers in (SetList.form).
   */
  outline?: { readonly plan: OutlinePlan; readonly level: number; readonly form: string };
}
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
export interface Seq {
  readonly group: string;
  readonly entries: Entry[];
  /** The ↳ lines; a new comment's words are typed in the document's quotes before the diff (quotes.ts). */
  readonly attach: Extract<FolderLine, { kind: "attach" }>[];
  /** Base blocks a move takes from their place. */
  readonly movedAway: Set<AnchorId>;
  /** Base blocks a refused line is or names: a mistyped anchor's nearest, each anchor a line the parser refused holds. */
  readonly spared: Set<AnchorId>;
  /** The ↳ lines, as "file:line", that a moved line's insert writes (attach.ts carried). */
  readonly carried: Set<string>;
  /** The body's last line, ⟦end of the document⟧, which holds the last section's page setup and no block. */
  readonly end?: Extract<FolderLine, { kind: "fixed" }>;
}
export interface Sink {
  readonly problems: FolderProblem[];
  readonly notes: FolderNote[];
}

/**
 * The sequence's lines in file order. `parsed`: the parser's problems; a line one names is refused already, and
 * the block a line it dropped starts with is not taken for deleted, since the line is still there.
 */
export function seqOf(
  view: BaseView,
  group: string,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  parsed: readonly FolderProblem[],
): Seq {
  const entries: Entry[] = [];
  const attach: Extract<FolderLine, { kind: "attach" }>[] = [];
  const refusedAt = new Set(
    parsed.flatMap((p) => (p.at === null ? [] : [`${p.at.file}:${p.at.line}`])),
  );
  const spared = new Set(
    parsed.flatMap((p) =>
      [...(p.wrote ?? "").matchAll(/\{([0-9a-z]{6})\}/gu)].flatMap((m) =>
        view.entries.has(m[1] as AnchorId) ? [m[1] as AnchorId] : [],
      ),
    ),
  );
  let end: Seq["end"];
  for (const f of view.files.get(group) ?? []) {
    const lines = now.get(f.path) ?? readFolderFile(f, f.text).lines;
    for (const line of lines) {
      const refused = refusedAt.has(`${line.at.file}:${line.at.line}`);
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
    carried: new Set<string>(),
  };
  return end === undefined ? seq : { ...seq, end };
}

const withoutAt = (l: FolderLine): string => JSON.stringify({ ...l, at: null });

function unknown(view: BaseView, seq: Seq, e: Entry, anchor: AnchorId, out: Sink): void {
  const issued = new Set((view.groups.get(seq.group) ?? []).map((b) => b.anchor));
  const near = nearestIssued(anchor, issued, 1)[0];
  const wrote = lineText(e.line);
  const said = `{${anchor}} is not an anchor of ${seq.group === "body" ? "the body" : seq.group}.`;
  const instead = near === undefined ? null : `{${near}}${wrote.slice(anchor.length + 2)}`;
  out.problems.push(
    problem({ code: "anchor_unknown", capability: null, said }, e.line.at, wrote, instead),
  );
  e.refused = true;
  if (near !== undefined) seq.spared.add(near);
}

/** The anchor checks: each anchored line paired with its block, or refused with the nearest issued anchor. */
export function checkAnchors(view: BaseView, seq: Seq, out: Sink): void {
  const byAnchor = new Map<AnchorId, Entry[]>();
  for (const e of seq.entries) {
    if (e.line.anchor === "new") continue;
    const b = view.entries.get(e.line.anchor);
    const known = b !== undefined && b.group === seq.group;
    if (e.refused) {
      // The parser refused the line: its block stays, and its problem is the parser's.
      if (known) e.base = b;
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
    const wrong = kindProblem(b, e.line);
    if (wrong !== null) {
      out.problems.push(problem(wrong, e.line.at, lineText(e.line), insteadOf(b, e.line)));
      e.refused = true;
    } else if (b.block.kind === "table" && tableFaceChanged(e.line, b.line))
      out.notes.push({ note: "table_face_kept", at: e.line.at });
    byAnchor.set(b.anchor, [...(byAnchor.get(b.anchor) ?? []), e]);
  }
  for (const [anchor, lines] of byAnchor) {
    if (lines.length < 2) continue;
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
      const all = lines.map((x) => x.line.at.line).join(" and ");
      const said = `{${anchor}} stands on lines ${all}. An anchor names one paragraph: keep it on one line and write the others with no anchor.`;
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

/**
 * Why an insert cannot rebuild this block where the agent moved its line, or null when it can: a paragraph, list item
 * or heading whose line holds no object and no link, carries no hand-set font and is not hidden. Its marks, style and
 * list are the new line's, as for any new line.
 */
function unmovable(b: ProjectedBlock, line: Anchored): string | null {
  if (b.kind === "row") return "a row moves only among its own table's rows";
  if (line.kind !== "block" || !("text" in b) || b.inCell !== null) return "it is not a paragraph";
  if (b.kind !== "paragraph" && b.kind !== "list_item" && b.kind !== "heading")
    return "it is not a paragraph";
  if (b.facts.includes("all_hidden") || line.meta.includes("all hidden"))
    return "a hidden paragraph cannot be written again";
  if (line.meta.includes("other formatting"))
    return "its hand-set fonts cannot be written again; take [other formatting] off the line to move it without them";
  const atoms = line.text.flatMap((t) => (t.t === "atom" ? [atomText(t.token)] : []));
  if (atoms.length > 0) return `it holds ${atoms.join(" and ")}, which a new line cannot hold`;
  if (line.text.some((t) => t.t === "link"))
    return "it holds a link, which a new line cannot hold yet";
  return null;
}

/** Why a moved line cannot be rebuilt here, or null when it can, in a document that names no bookmark. */
export function rebuildable(view: BaseView, e: Entry): string | null {
  const b = e.base?.block;
  if (b === undefined) return "it is not a paragraph";
  if (!view.moveSafe)
    return "the document refers to its own bookmarks, which a moved paragraph would lose";
  return unmovable(b, e.line);
}

function after(seq: Seq, index: number): string {
  for (let k = index - 1; k >= 0; k--) {
    const e = seq.entries[k];
    if (e !== undefined && e.line.anchor !== "new") return `line ${e.line.at.line}`;
  }
  return "the start of the file";
}

/**
 * Where a moved block goes back: after the agent's line that holds the block before it in the base, passing blocks
 * whose lines moved with it, so the place named is never the line's own run.
 */
function backAfter(
  view: BaseView,
  seq: Seq,
  e: Entry,
  b: BaseEntry,
  spine: ReadonlySet<number>,
): string {
  const blocks = view.groups.get(seq.group) ?? [];
  for (let o = b.order - 1; o >= 0; o--) {
    const before = blocks[o];
    const k = seq.entries.findIndex((x) => x.line.anchor === before?.anchor);
    if (before === undefined || k < 0 || !spine.has(k)) continue;
    const held = seq.entries[k]?.line.at;
    if (held === undefined) return `after {${before.anchor}}`;
    return held.file === e.line.at.file
      ? `after line ${held.line}`
      : `after ${held.file} line ${held.line}`;
  }
  return "at the start of the file";
}

/**
 * The moved line's words written as a new line, which saves, when that loses none of its content: only hand-set fonts
 * the reason names go. A line with an object or a link has no such line.
 */
const asNewLine = (line: Anchored): string | null =>
  line.kind === "block" && !line.text.some((t) => t.t === "atom" || t.t === "link")
    ? lineText({ ...line, anchor: "new", meta: line.meta.filter((m) => !FACTS.has(m)) })
    : null;

const tableOf = (e: Entry | undefined): AnchorId | null => {
  const b = e?.base?.block;
  return b === undefined ? null : b.kind === "table" ? b.anchor : b.kind === "row" ? b.table : null;
};

/**
 * The unmoved line at k, or with `walk` the nearest one above k, when it is a paragraph of the body, which a moved
 * table's new table can go after or before: lines moved between it and the table go after it too, in their order.
 */
function still(seq: Seq, spine: ReadonlySet<number>, k: number, walk: boolean): AnchorId | null {
  for (let j = k; j >= 0 && j < seq.entries.length; j--) {
    if (!spine.has(j)) {
      if (walk) continue;
      return null;
    }
    const b = seq.entries[j]?.base;
    return b !== null && b !== undefined && "text" in b.block && b.block.inCell === null
      ? b.anchor
      : null;
  }
  return null;
}

/**
 * Each table whose lines moved whole: its line first, then its rows and new rows only, all off the spine, with an
 * unmoved paragraph before or after them, past moved lines, beside which its new table goes.
 */
function movedTables(
  seq: Seq,
  spine: ReadonlySet<number>,
): Map<AnchorId, NonNullable<Entry["relocated"]>> {
  const out = new Map<AnchorId, NonNullable<Entry["relocated"]>>();
  // A table in a cell moves only with its row (nested.ts): never as a table of its own.
  const off = seq.entries.flatMap((e, k) =>
    spine.has(k) || e.refused || isNested(e) ? [] : [tableOf(e)],
  );
  for (const t of new Set(off)) {
    if (t === null) continue;
    const ks = seq.entries.flatMap((e, k) => (tableOf(e) === t ? [k] : []));
    const first = ks[0] ?? -1;
    let end = ks.at(-1) ?? -1;
    while (seq.entries[end + 1]?.line.kind === "row" && seq.entries[end + 1]?.base === null) end++;
    const whole =
      seq.entries[first]?.base?.block.kind === "table" &&
      ks.every((k) => !spine.has(k) && seq.entries[k]?.refused === false) &&
      seq.entries
        .slice(first, end + 1)
        .every((e) => tableOf(e) === t || (e.base === null && e.line.kind === "row"));
    const after = still(seq, spine, first - 1, true);
    const before = still(seq, spine, end + 1, false);
    if (whole && (after !== null || before !== null))
      out.set(t, after !== null ? { after, before: null } : { after: null, before });
  }
  return out;
}

/**
 * A row line moved among its own table's lines, which a new row like it at its place and the old row deleted rebuild
 * (diff/row-new.ts): the nearest line above it that keeps its block is its table's or one of its rows.
 */
function rowStays(seq: Seq, k: number, b: BaseEntry): boolean {
  if (b.block.kind !== "row" || seq.entries[k]?.line.kind !== "row") return false;
  const table = b.block.table;
  const inner = isNested(seq.entries[k] as Entry);
  for (let j = k - 1; j >= 0; j--) {
    const x = seq.entries[j];
    if (x === undefined || (x.base === null && x.line.kind === "row")) continue;
    // An outer row's own table is above the lines of the tables in its rows' cells.
    if (!inner && isNested(x)) continue;
    const a = x.base?.block;
    return a !== undefined && (a.anchor === table || (a.kind === "row" && a.table === table));
  }
  return false;
}

/** The spine check: blocks off the longest run in order moved, rebuilt as a delete and an insert, or refused. */
export function checkSpine(view: BaseView, seq: Seq, out: Sink): void {
  const pairs = seq.entries
    .flatMap((e, k): [number, number][] =>
      e.base === null || e.refused ? [] : [[e.base.order, k]],
    )
    .sort((x, y) => x[0] - y[0]);
  // A line that holds an object, such as a note mark, which no new line can hold: the spine keeps it if it can.
  const fixed = (k: number): boolean => {
    const e = seq.entries[k];
    const b = e?.base?.block;
    return (
      b !== undefined &&
      "text" in b &&
      b.inCell === null &&
      e?.line.kind === "block" &&
      e.line.text.some((t) => t.t === "atom")
    );
  };
  const spine = new Set(spineOf(pairs, fixed).map(([, k]) => k));
  const tables = movedTables(seq, spine);
  seq.entries.forEach((e, k) => {
    if (e.base === null || e.refused || spine.has(k)) return;
    const t = tableOf(e);
    const moved = t === null ? undefined : tables.get(t);
    if (moved !== undefined) {
      e.relocated = moved;
      return;
    }
    const b = e.base;
    const why = rowStays(seq, k, b) ? null : rebuildable(view, e);
    if (why === null) {
      e.base = null;
      e.moved = true;
      e.from = b;
      seq.movedAway.add(b.anchor);
      out.notes.push({ note: "moved_as_delete_insert", at: e.line.at });
      return;
    }
    e.refused = true;
    e.away = true;
    const back = backAfter(view, seq, e, b, spine);
    const instead = asNewLine(e.line);
    const or =
      instead === null
        ? "and move the lines around it instead"
        : "or delete it there and write its words here as a new line";
    const said = `{${b.anchor}} was moved: it is now after ${after(seq, k)}. A save cannot move this line, since ${why}: put it back ${back}, ${or}.`;
    out.problems.push(
      problem({ code: "moved", capability: "move", said }, e.line.at, lineText(e.line), instead),
    );
  });
}
