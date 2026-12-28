// A block off the spine is moved: a delete and an insert when an insert can rebuild it, else refused.
import type { ProjectedBlock } from "@agentic-office/contracts";
import { atomText } from "@agentic-office/contracts/marks";
import { increasing } from "../../../core/compare/align.ts";
import type { AnchorId } from "@agentic-office/types";
import type { Anchored, BaseEntry, BaseView } from "./base.ts";
import { FACTS } from "./block.ts";
import { lineText } from "./line.ts";
import { asItStands, goesAsIs, stoodOn, underIt, wayThere } from "./moved-as-is.ts";
import { goesWhole } from "./moved-line.ts";
import { heldByPending, heldByReject, type Unmoved } from "./moved-pending.ts";
import { problem } from "./problems.ts";
import { isNested } from "./nested.ts";
import type { Entry, Seq, Sink } from "./seq.ts";
import { moreThanWords } from "./rows-leave.ts";
import { rowSpot } from "./row-moved.ts";
import { notWritten, rowsAside } from "./rows-order.ts";
import { spineOf } from "./spine.ts";
import { movedTables } from "./table-moved.ts";

/**
 * Why an insert cannot rebuild this block where the agent moved its line, or null when it can: a paragraph, list item
 * or heading whose line holds no object, carries no hand-set font and is not hidden, nor a link where a save writes
 * none (`links`); a paragraph that goes `whole` takes its fields along. Its marks, style, list and links are the new
 * line's, as for any new line.
 */
function unmovable(
  b: ProjectedBlock,
  line: Anchored,
  links: boolean,
  whole: boolean,
): string | null {
  if (b.kind === "row") return "a row of a table in a cell moves only among its own table's rows";
  if (line.kind !== "block" || !("text" in b)) return "it is not a paragraph";
  if (b.kind !== "paragraph" && b.kind !== "list_item" && b.kind !== "heading")
    return "it is not a paragraph";
  if (b.facts.includes("all_hidden") || line.meta.includes("all hidden"))
    return "a hidden paragraph cannot be written again";
  const atoms = line.text.flatMap((t) => (t.t === "atom" ? [atomText(t.token)] : []));
  if (atoms.length > 0 && !whole)
    return `it holds ${atoms.join(" and ")}, which a new line cannot hold`;
  if (!links && line.text.some((t) => t.t === "link"))
    return "it holds a link, which a new line cannot hold yet";
  return null;
}

/**
 * Whether a move of this line would lose a bookmark the document refers to. A move takes the paragraph's bookmarks
 * along, but where the paragraph is written anew (goesWhole) or holds a pending change of its words; a tracked one
 * leads what refers to them to the new place, but where something no save leads elsewhere does (`held`).
 */
function losesBookmark(view: BaseView, e: Entry, b: BaseEntry): boolean {
  if (view.moveSafe || view.base.bookmarked?.has(b.anchor) !== true) return false;
  const pending = "text" in b.block && b.block.pending.some((p) => p.kind !== "format");
  const held = view.tracked === true && view.base.held?.has(b.anchor) === true;
  return held || pending || !goesWhole(b, e.line, e.kind);
}

/** Why a moved line cannot be rebuilt here, or null when it can. */
export function rebuildable(view: BaseView, e: Entry): string | null {
  const b = e.base;
  if (b === null) return "it is not a paragraph";
  if (losesBookmark(view, e, b))
    return "the document refers to its own bookmarks, and this paragraph would lose the one it holds";
  const why = unmovable(b.block, e.line, view.links === true, goesWhole(b, e.line, e.kind));
  return why ?? stoodOn(view, b.anchor);
}

function after(seq: Seq, index: number): string {
  for (let k = index - 1; k >= 0; k--) {
    const e = seq.entries[k];
    if (e !== undefined && (e.line.anchor !== "new" || e.again === true)) return `line ${e.line.at.line}`;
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
    const k = seq.entries.findIndex((x) => (x.again === true ? x.base : x.line)?.anchor === before?.anchor);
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
 * the reason names go. A line with an object has no such line, nor one with a link where a save writes none.
 */
const asNewLine = (line: Anchored, links: boolean): string | null =>
  line.kind === "block" && !line.text.some((t) => t.t === "atom" || (!links && t.t === "link"))
    ? lineText({ ...line, anchor: "new", meta: line.meta.filter((m) => !FACTS.has(m)) })
    : null;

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

/** Why the save cannot move the line at k off the spine, or null when a delete and an insert rebuild its block. */
function unmoved(view: BaseView, seq: Seq, k: number, e: Entry, b: BaseEntry): Unmoved | null {
  if (rowStays(seq, k, b)) {
    const more = notWritten(view, e);
    if (more.length === 0) return heldByReject(view, seq, b);
    const why = `it holds ${more.join(" and ")}, which a row written anew cannot hold`;
    const or = view.tracked === true ? "or save the move in a save without --track" : "and move the rows around it instead";
    return { why, or, instead: null };
  }
  // A row that goes to another table, or a new one, is a new row there.
  if (b.block.kind === "row" && e.line.kind === "row" && !isNested(e)) {
    const more = moreThanWords(view, seq, e);
    const why = more === null ? null : `${more}, which a new row of another table cannot hold`;
    return why === null ? null : { why, or: "and move the lines around it instead", instead: null };
  }
  if (view.base.standsOn?.has(b.anchor) === true)
    return { why: "the paragraph it stands on holds it", or: "and move that paragraph's line with it", instead: null };
  const why = rebuildable(view, e);
  if (why === null) return heldByPending(view, seq, e, b);
  const way = wayThere(view, seq, k, why);
  if (way !== null) return way;
  const instead = asNewLine(e.line, view.links === true);
  const or =
    instead === null
      ? "and move the lines around it instead"
      : "or delete it there and write its words here as a new line";
  return { why, or, instead };
}

/** Whether a line holds a note's mark, a picture or another object that no line written anew can hold. */
const holdsObject = (line: Anchored): boolean => {
  const texts = line.kind === "block" ? [line.text] : line.kind === "row" ? line.cells.flat() : [];
  return texts.flat().some((t) => t.t === "atom" && !/^⟦(?:field|equation)/u.test(atomText(t.token)));
};

/** Whether a line's block is a table cell's paragraph, taken out of its row (seq.ts outOfCell). */
const ofCell = (b: BaseEntry): boolean => "text" in b.block && b.block.inCell !== null;

function goes(seq: Seq, e: Entry, b: BaseEntry, out: Sink): void {
  e.base = null;
  e.moved = true;
  e.from = b;
  seq.movedAway.add(b.anchor);
  if (b.block.kind === "row") out.follows.push([b.anchor, e.line.at]);
  out.notes.push({ note: "moved_as_delete_insert", at: e.line.at });
}

/**
 * Of the lines given their blocks between two others' (repair.ts), in file order, those whose blocks stand in another
 * order there: each moves as a line with its anchor does, or is a new line where no save can move it.
 */
export function moveCrossed(view: BaseView, seq: Seq, given: readonly Entry[], out: Sink): void {
  const order = given.flatMap((e, k): [number, number][] => (e.base === null ? [] : [[k, e.base.order]]));
  const kept = new Set(increasing(order).map(([k]) => k));
  given.forEach((e, k) => {
    const b = e.base;
    if (b === null || kept.has(k)) return;
    const at = seq.entries.indexOf(e);
    if (unmoved(view, seq, at, e, b) === null) goes(seq, e, b, out);
    else if (!goesAsIs(view, seq, at)) e.base = null;
  });
}

/** Whether every line of a block stands in the document's order, none of them a cell's paragraph. */
function inOrder(seq: Seq): boolean {
  let last = -1;
  return seq.entries.every((e) => {
    if (e.base === null || e.refused) return true;
    const before = last;
    last = e.base.order;
    return last > before && !ofCell(e.base);
  });
}

/** The spine check: blocks off the longest run in order moved, rebuilt as a delete and an insert, or refused. */
export function checkSpine(view: BaseView, seq: Seq, out: Sink): void {
  if (inOrder(seq)) return;
  const aside = rowsAside(view, seq);
  const pairs = seq.entries
    .flatMap((e, k): [number, number][] =>
      e.base === null || e.refused || ofCell(e.base) || aside.has(k) ? [] : [[e.base.order, k]],
    )
    .sort((x, y) => x[0] - y[0]);
  // Where each section break's line is now, by the ordinal of the paragraph that holds it.
  const breaks = new Map(
    seq.entries.flatMap((e, k) =>
      e.base?.block.kind === "section_mark" && e.base.block.scope === "body"
        ? [[e.base.block.ordinal, k] as const]
        : [],
    ),
  );
  // A line that cannot move, such as one that holds a note mark, which no new line can hold, or the section break under
  // it, which no save moves, or a table of contents: the spine keeps it if it can, and the lines around it move.
  const stays = (k: number): boolean => {
    const b = seq.entries[k]?.base?.block;
    if (b?.kind === "opaque") return view.base.standsOn?.has(b.anchor) !== true;
    if (b?.kind === "section_mark") return true;
    return b !== undefined && "text" in b && b.scope === "body" && (breaks.get(b.ordinal) ?? -1) > k;
  };
  const fixed = (k: number): boolean => {
    const e = seq.entries[k];
    const b = e?.base?.block;
    if (stays(k)) return true;
    if (b === undefined || !("text" in b) || b.inCell !== null || e?.line.kind !== "block")
      return false;
    return rebuildable(view, e) !== null;
  };
  // Of two ways as short, the one that leaves a line with somebody's undecided change where it is.
  const held = (k: number): boolean => {
    const e = seq.entries[k];
    return e?.base != null && e.line.kind === "block" && heldByPending(view, seq, e, e.base) !== null;
  };
  const by = (rule: (k: number) => boolean): Set<number> => new Set(spineOf(pairs, rule, held).map(([, k]) => k));
  const parts = (on: ReadonlySet<number>, rule: (k: number) => boolean): boolean => pairs.some(([, k]) => rule(k) && !on.has(k));
  // The lines known to have moved go, unless one of them cannot; and one that goes as it stands gives way to one that no
  // save moves.
  const { went } = view;
  let spine = by((k) => stays(k) || went?.has(seq.entries[k]?.base?.anchor as AnchorId) !== true);
  if (went === undefined || went.size === 0 || parts(spine, (k) => fixed(k) && asItStands(view, seq, k) === null)) spine = by(fixed);
  if (parts(spine, stays)) spine = by(stays);
  const tables = movedTables(view, seq, spine);
  seq.entries.forEach((e, k) => {
    if (e.base === null || e.refused || spine.has(k) || e.relocated !== undefined) return;
    const moved = tables.get(e);
    if (moved !== undefined && "why" in moved) {
      e.refused = true;
      e.away = true;
      if (moved.lines[0] !== e) return;
      out.joined.push(moved.lines.map((x) => x.line.at));
      const back = backAfter(view, seq, e, e.base, spine);
      const said = `{${e.base.anchor}} was moved: it is now after ${after(seq, k)}. With changes tracked a save puts a copy of the table here and deletes it there, and ${moved.why}: put its lines back ${back}, or save the move in a save without --track.`;
      out.problems.push(problem({ code: "moved", capability: "move", said }, e.line.at, lineText(e.line), null));
      return;
    }
    if (moved !== undefined) {
      e.relocated = moved;
      return;
    }
    const b = e.base;
    const spot = rowStays(seq, k, b) ? rowSpot(view, seq, spine, k) : null;
    if (spot !== null) {
      e.rowTo = spot;
      return;
    }
    // Direct, a paragraph with a picture goes there as it stands, not as a copy.
    if (view.tracked !== true && holdsObject(e.line) && goesAsIs(view, seq, k)) return;
    const no = unmoved(view, seq, k, e, b);
    if (no === null) {
      goes(seq, e, b, out);
      return;
    }
    if (goesAsIs(view, seq, k)) return;
    // One that is the block's by its words alone is a new line instead, and the block's own is gone.
    if (e.again === true && !holdsObject(e.line) && stoodOn(view, b.anchor) === null) {
      e.base = null;
      return;
    }
    const beside = underIt(view, seq, k) ?? [];
    for (const x of [e, ...beside]) {
      x.refused = true;
      x.away = true;
    }
    if (beside.length > 0) out.joined.push([e, ...beside].map((x) => x.line.at));
    // A cell's paragraph is no line of the sequence, so its row keeps it until this line is saved (carried.ts).
    if (ofCell(b)) e.base = null;
    const back = ofCell(b) ? "in its cell" : backAfter(view, seq, e, b, spine);
    const said = `{${b.anchor}} was moved: it is now after ${after(seq, k)}. A save cannot move this line, since ${no.why}: put it back ${back}, ${no.or}.`;
    out.problems.push(
      problem({ code: "moved", capability: "move", said }, e.line.at, lineText(e.line), no.instead),
    );
  });
}
