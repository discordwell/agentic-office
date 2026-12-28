// A table whose lines moved whole goes to their place itself, with every edit of its lines made in it where it stood
// (core/ops/table-move.ts, plan/cut.ts "moves"); one whose rows no longer fit it is made again there (replace.ts).
import { atomText } from "@agentic-office/contracts/marks";
import type { FolderChange } from "@agentic-office/contracts/folder";
import type { AnchorId, NewBlock } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { isNested } from "./nested.ts";
import type { Entry, Seq } from "./seq.ts";

/** Where a table moved whole goes, or why it cannot, with its lines, its own first. */
export type MovedTable =
  | NonNullable<Entry["relocated"]>
  | { readonly why: string; readonly lines: readonly Entry[] };

const tableOf = (e: Entry | undefined): AnchorId | null => {
  const b = e?.base?.block;
  return b === undefined ? null : b.kind === "table" ? b.anchor : b.kind === "row" ? b.table : null;
};

/**
 * The unmoved line at k, or with `walk` the nearest one above k, when it is a paragraph of the body, which a moved
 * table can go after or before: lines moved between it and the table go after it too, in their order.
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

/** What of table `t` no copy of it takes along, in words: an object a line shows, or a bookmark a field or link names. */
function notCopied(view: BaseView, lines: readonly Entry[]): string | null {
  const own = lines.flatMap((e) => (e.base === null ? [] : [e.base]));
  const cells = own.flatMap((b) => (b.line.kind === "row" ? b.line.cells.flat(2) : []));
  const atoms = cells.flatMap((x) => (x.t === "atom" ? [atomText(x.token)] : [])).filter((x) => x !== "⟦table⟧");
  if (atoms.length > 0) return `no copy can hold its ${[...new Set(atoms)].join(" and ")}`;
  const marked = own.some((b) => (b.cells ?? []).flat().some((a) => view.base.bookmarked?.has(a)));
  return marked && !view.moveSafe
    ? "the document refers to its own bookmarks, one of which this table holds and would lose"
    : null;
}

/** Whether these lines' blocks stand in the document's order. */
const inOrder = (lines: readonly Entry[]): boolean =>
  lines
    .flatMap((e) => (e.base === null ? [] : [e.base.order]))
    .every((o, i, all) => i === 0 || o > (all[i - 1] ?? 0));

/**
 * Each line of a table whose lines moved whole: its line first, then its rows, the lines of the tables in its cells and
 * new rows only, all off the spine. Its place names the unmoved paragraph before or after them, past moved lines, or
 * neither where none is there.
 */
export function movedTables(
  view: BaseView,
  seq: Seq,
  spine: ReadonlySet<number>,
): Map<Entry, MovedTable> {
  const out = new Map<Entry, MovedTable>();
  // A table in a cell moves only with its row (nested.ts): never as a table of its own.
  const off = seq.entries.flatMap((e, k) =>
    spine.has(k) || e.refused || isNested(e) ? [] : [tableOf(e)],
  );
  for (const t of new Set(off)) {
    if (t === null) continue;
    const ks = seq.entries.flatMap((e, k) => (tableOf(e) === t ? [k] : []));
    const first = ks[0] ?? -1;
    let end = ks.at(-1) ?? -1;
    const goesOn = (e: Entry | undefined): boolean =>
      e !== undefined && ((e.line.kind === "row" && e.base === null) || isNested(e));
    while (goesOn(seq.entries[end + 1])) end++;
    const lines = seq.entries.slice(first, end + 1);
    const whole =
      seq.entries[first]?.base?.block.kind === "table" &&
      ks.every((k) => !spine.has(k) && seq.entries[k]?.refused === false) &&
      lines.every((e) => tableOf(e) === t || goesOn(e)) &&
      inOrder(lines.filter(isNested));
    const after = still(seq, spine, first - 1, true);
    const before = still(seq, spine, end + 1, false);
    if (!whole) continue;
    const why = view.tracked === true ? notCopied(view, lines) : null;
    const place = { after, before: after === null ? before : null };
    const moved = why === null ? place : { why, lines };
    for (const e of lines) if (e.base !== null) out.set(e, moved);
  }
  return out;
}

type Spot = Pick<Extract<FolderChange, { c: "moved" }>, "after" | "before" | "beside">;

/**
 * The place of the table whose lines run from entry `first` to before `end`: after the nearest line above whose block
 * stands there once the save's other lines are written, a new one's too, or before the nearest below.
 */
function spotOf(
  seq: Seq,
  skipped: ReadonlySet<Entry>,
  first: number,
  end: number,
): Spot | null {
  const near = (from: number, step: 1 | -1): Entry | undefined => {
    for (let k = from; k >= 0 && k < seq.entries.length; k += step) {
      const e = seq.entries[k] as Entry;
      const elsewhere = e.away === true || (e.relocated !== undefined && e.base !== null);
      if (!skipped.has(e) && !elsewhere && !isNested(e) && !(e.base === null && e.refused)) return e;
    }
    return undefined;
  };
  // Nothing goes beside an object that is a block of its own, as a table of contents, or a section's break: what is
  // below it takes it.
  const [over, below] = [near(first - 1, -1), near(end, 1)];
  const above = (over?.base?.block.kind === "opaque" || over?.base?.block.kind === "section_mark") && below?.base != null && "text" in below.base.block ? undefined : over;
  const e = above ?? below;
  if (e === undefined) return null;
  const where = above === undefined ? "before" : "after";
  if (e.base === null) return { after: null, before: null, beside: { at: e.line.at, where } };
  const anchor = tableOf(e) ?? e.base.anchor;
  return where === "after" ? { after: anchor, before: null } : { after: null, before: anchor };
}

/**
 * The change that takes the block of entry `first`, a table whose lines go up to before entry `end` or a paragraph
 * (moved-as-is.ts), to the place its line moved to.
 */
export function moveBlock(
  view: BaseView,
  seq: Seq,
  skipped: ReadonlySet<Entry>,
  first: number,
  end: number,
  apart: Pick<NewBlock, "apart">,
  out: Collect,
): void {
  const head = seq.entries[first];
  const base = head?.base;
  if (head?.relocated === undefined || base === null || base === undefined) return;
  const spot: Spot = spotOf(seq, skipped, first, end) ?? head.relocated;
  const at = head.line.at;
  const copied = view.tracked === true ? { copied: true as const } : {};
  const change = { c: "moved" as const, anchor: base.anchor, at, from: base.line.at };
  out.change(out.key(at), { ...change, ...spot, ...apart, ...copied });
  // It goes beside a new line once that line is written, and waits with it, each of its lines where the agent put it. A
  // copy's rows are new ones, so an edit of one that cannot be written keeps the table where it is.
  const lines = seq.entries.slice(first, end).map((e) => e.line.at);
  if (spot.beside !== undefined) out.joined.push([spot.beside.at, ...lines]);
  else if (view.tracked === true) out.joined.push(lines);
}
