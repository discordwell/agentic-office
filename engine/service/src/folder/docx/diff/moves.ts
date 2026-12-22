// A block off the spine is moved: a delete and an insert when an insert can rebuild it, else refused.
import type { ProjectedBlock } from "@agentic-office/contracts";
import { atomText } from "@agentic-office/contracts/marks";
import { pendingLine } from "@agentic-office/contracts/view";
import type { AnchorId } from "@agentic-office/types";
import type { Anchored, BaseEntry, BaseView } from "./base.ts";
import { FACTS } from "./block.ts";
import { lineText } from "./line.ts";
import { goesWhole } from "./moved-line.ts";
import { problem } from "./problems.ts";
import { isNested } from "./nested.ts";
import { readAttach } from "../parse/attach.ts";
import type { Entry, Seq, Sink } from "./seq.ts";
import { spineOf } from "./spine.ts";

/**
 * Why an insert cannot rebuild this block where the agent moved its line, or null when it can: a paragraph, list item
 * or heading whose line holds no object, carries no hand-set font and is not hidden, nor a link where a save writes
 * none (`links`). Its marks, style, list and links are the new line's, as for any new line.
 */
function unmovable(b: ProjectedBlock, line: Anchored, links: boolean): string | null {
  if (b.kind === "row") return "a row moves only among its own table's rows";
  if (line.kind !== "block" || !("text" in b) || b.inCell !== null) return "it is not a paragraph";
  if (b.kind !== "paragraph" && b.kind !== "list_item" && b.kind !== "heading")
    return "it is not a paragraph";
  if (b.facts.includes("all_hidden") || line.meta.includes("all hidden"))
    return "a hidden paragraph cannot be written again";
  const atoms = line.text.flatMap((t) => (t.t === "atom" ? [atomText(t.token)] : []));
  if (atoms.length > 0) return `it holds ${atoms.join(" and ")}, which a new line cannot hold`;
  if (!links && line.text.some((t) => t.t === "link"))
    return "it holds a link, which a new line cannot hold yet";
  return null;
}

/**
 * Whether a move of this line would lose a bookmark the document refers to. One made directly takes the paragraph's
 * bookmarks along, but where the paragraph is written anew (goesWhole) or holds a pending change of its words.
 */
function losesBookmark(view: BaseView, e: Entry, b: BaseEntry): boolean {
  if (view.moveSafe || view.base.bookmarked?.has(b.anchor) !== true) return false;
  const pending = "text" in b.block && b.block.pending.some((p) => p.kind !== "format");
  return view.tracked === true || pending || !goesWhole(b, e.line, e.kind);
}

/** Why a moved line cannot be rebuilt here, or null when it can. */
export function rebuildable(view: BaseView, e: Entry): string | null {
  const b = e.base;
  if (b === null) return "it is not a paragraph";
  if (losesBookmark(view, e, b))
    return "the document refers to its own bookmarks, and this paragraph would lose the one it holds";
  return unmovable(b.block, e.line, view.links === true);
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
 * the reason names go. A line with an object has no such line, nor one with a link where a save writes none.
 */
const asNewLine = (line: Anchored, links: boolean): string | null =>
  line.kind === "block" && !line.text.some((t) => t.t === "atom" || (!links && t.t === "link"))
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

/**
 * Why a direct save cannot move this block, and what makes the move, where it holds another author's pending insertion
 * that no ↳ line of the save decides: a move takes their words out of their change undecided. Accepted, they are the
 * save's and move with the line; tracked, the move is a deletion inside their insertion and an insertion of the save's.
 */
function undecided(view: BaseView, seq: Seq, b: BaseEntry): Unmoved | null {
  if (view.tracked === true || !("text" in b.block)) return null;
  const decided = seq.attach.flatMap((a) => {
    const f = a.owner === b.anchor ? readAttach(a.raw) : null;
    return f?.k === "pending" && f.verb !== "pending" ? [f] : [];
  });
  const p = b.block.pending.find(
    (x) =>
      x.kind === "insertion" &&
      !x.yours &&
      !decided.some((f) => f.author === x.author && f.text === x.text),
  );
  if (p === undefined) return null;
  return {
    why: `it holds ${p.author === "" ? "no author" : p.author}'s pending insertion ("${p.text}"), which a move would take out of their change undecided`,
    or: `or write ${pendingLine(p).replace(/^↳ pending /u, "↳ accept ")} under it in this save, and its words move as yours`,
    // Their words written as a new line would be the save's, and the old line's deletion would take them too.
    instead: null,
  };
}

/** Why a save cannot move a line, what else to do, and the line that saves where there is one. */
interface Unmoved {
  readonly why: string;
  readonly or: string;
  readonly instead: string | null;
}

/** Why the save cannot move the line at k off the spine, or null when a delete and an insert rebuild its block. */
function unmoved(view: BaseView, seq: Seq, k: number, e: Entry, b: BaseEntry): Unmoved | null {
  if (rowStays(seq, k, b)) return null;
  const why = rebuildable(view, e);
  if (why === null) return undecided(view, seq, b);
  const instead = asNewLine(e.line, view.links === true);
  const or =
    instead === null
      ? "and move the lines around it instead"
      : "or delete it there and write its words here as a new line";
  return { why, or, instead };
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
    const no = unmoved(view, seq, k, e, b);
    if (no === null) {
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
    const said = `{${b.anchor}} was moved: it is now after ${after(seq, k)}. A save cannot move this line, since ${no.why}: put it back ${back}, ${no.or}.`;
    out.problems.push(
      problem({ code: "moved", capability: "move", said }, e.line.at, lineText(e.line), no.instead),
    );
  });
}
