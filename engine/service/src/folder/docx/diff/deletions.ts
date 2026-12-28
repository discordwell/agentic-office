// The blocks no line holds any more, as deletions: consecutive ones in one change, placed after the line before
// them; a table's head only with all its rows; and the body's empty last paragraph kept, and the empty one between
// two tables (apart.ts).
import type { PendingChange } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import { keptBetween } from "./apart.ts";
import type { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { problem, tableShape } from "./problems.ts";
import { rowsOf } from "./rows.ts";
import type { Seq } from "./seq.ts";

/**
 * A section break or a block object, which the core may refuse (core/ops/drop.ts): its line taken out is a deletion
 * and a place of its own (places.ts), so a refusal of it holds back no line around it. A section break whose
 * paragraph's words go in the same run goes with them: they are one paragraph.
 */
export const deletedAlone = (b: BaseEntry): boolean =>
  b.block.kind === "section_mark" || b.block.kind === "opaque";

/** A section break whose paragraph's text line is the run's last: a section mark shares its paragraph's ordinal. */
const endsItsText = (b: BaseEntry, run: readonly BaseEntry[]): boolean => {
  const last = run.at(-1);
  return (
    b.block.kind === "section_mark" &&
    last !== undefined &&
    last.order === b.order - 1 &&
    "text" in last.block &&
    last.block.ordinal === b.block.ordinal
  );
};

function deletionKey(seq: Seq, base: readonly BaseEntry[], first: BaseEntry, out: Collect): number {
  const lineOf = new Map(
    seq.entries.flatMap((e) => (e.base === null ? [] : [[e.base.anchor, e.line.at] as const])),
  );
  for (let k = first.order - 1; k >= 0; k--) {
    const at = lineOf.get(base[k]?.anchor as AnchorId);
    if (at !== undefined) return out.key(at, true);
  }
  return out.key(seq.entries[0]?.line.at ?? null) - 0.5;
}

/**
 * The lines of a field over several paragraphs, as a table of contents outside a control, that the agent took out
 * while others of it stay: held, each named with what to write (with no word of the field). All of its lines go
 * together.
 */
function splitFields(
  view: BaseView,
  deleted: readonly BaseEntry[],
  gone: ReadonlySet<AnchorId>,
  out: Collect,
): Set<AnchorId> {
  const held = new Set<AnchorId>();
  for (const s of view.base.spans ?? []) {
    const taken = s.anchors.filter((a) => gone.has(a));
    if (taken.length === 0 || taken.length === s.anchors.length) continue;
    for (const b of deleted.filter((x) => taken.includes(x.anchor))) {
      const said = `This line is one of the ${s.anchors.length} lines of one ⟦field ${s.field}⟧, which a save deletes whole or not at all: delete every line that holds it, or put this one back.`;
      const p = problem(
        { code: "not_expressible", capability: null, said },
        b.line.at,
        null,
        lineText(b.line),
      );
      out.problems.push(p);
      out.pinned.set(p, b.anchor);
      held.add(b.anchor);
    }
  }
  return held;
}

/**
 * The deleted blocks with each table whose line alone was left: its rows all gone and none typed under it, the table
 * goes with them, as a table has rows, and its line is no line of the sequence any more.
 */
export function withEmptied(view: BaseView, seq: Seq, deleted: readonly BaseEntry[]): BaseEntry[] {
  if (deleted.length === 0) return [];
  const gone = new Set(deleted.map((b) => b.anchor));
  const heads = seq.entries.flatMap((e, k) => {
    const b = e.base;
    if (b === null || b.block.kind !== "table" || e.refused) return [];
    const rows = rowsOf(view, seq.group, b.anchor);
    const typed = seq.entries[k + 1]?.line.kind === "row" && seq.entries[k + 1]?.base === null;
    return rows.length > 0 && !typed && rows.every((r) => gone.has(r.anchor)) ? [{ e, b }] : [];
  });
  for (const { e } of heads) seq.entries.splice(seq.entries.indexOf(e), 1);
  return [...deleted, ...heads.map((h) => h.b)].sort((x, y) => x.order - y.order);
}

/** The paragraphs a block's lines show: itself, or the cells' of a row or of a table's rows. */
function paragraphsOf(view: BaseView, seq: Seq, b: BaseEntry): readonly AnchorId[] {
  if (b.block.kind === "table")
    return rowsOf(view, seq.group, b.anchor).flatMap((r) => (r.cells ?? []).flat());
  return b.block.kind === "row" ? (b.cells ?? []).flat() : [b.anchor];
}

/**
 * The pending deletions in the lines `run` that a direct save takes out. Their words are struck and no words of the
 * lines, so the lines' own deletion leaves them, and without a paragraph of their own they would stand in the next one.
 * None of a line that moves, which waits for their decision (moved-pending.ts).
 */
function struckIn(
  view: BaseView,
  seq: Seq,
  run: readonly BaseEntry[],
): { readonly struck?: readonly PendingChange[] } {
  if (view.tracked === true) return {};
  const moved = new Set(seq.entries.flatMap((e) => (e.from === undefined ? [] : [e.from.anchor])));
  const struck = run
    .filter((b) => !moved.has(b.anchor))
    .flatMap((b) => paragraphsOf(view, seq, b))
    .flatMap((a) => {
      const block = view.base.blocks.get(a)?.block;
      return block !== undefined && "text" in block ? block.pending : [];
    })
    .filter((p) => p.kind === "deletion" && p.carried !== true);
  return struck.length === 0 ? {} : { struck };
}

/** The blocks no line holds any more, consecutive ones in one change; a table's head goes only with all its rows. */
export function deletions(
  view: BaseView,
  seq: Seq,
  deleted: readonly BaseEntry[],
  out: Collect,
): void {
  const base = view.groups.get(seq.group) ?? [];
  const gone = new Set(deleted.map((b) => b.anchor));
  // The body ends with a paragraph the core keeps: deleting it when already empty does nothing, save to a list item,
  // whose bullet goes (core/ops/delete.ts). When new lines come after every line that stays (ao new's starter written
  // over, or such lines held by a save before), their run goes after it (place.ts), so it goes.
  const end = seq.group === "body" ? base.at(-1) : undefined;
  const stays = seq.entries.findLastIndex((e) => e.base !== null);
  const after = seq.entries.slice(stays + 1).some((e) => e.base === null && !e.refused);
  const bare =
    end !== undefined &&
    "text" in end.block &&
    end.block.text === "" &&
    end.block.kind !== "list_item";
  const kept = !after && bare ? end : null;
  if (kept !== null && gone.has(kept.anchor))
    out.notes.push({ note: "last_kept", at: kept.line.at });
  const split = splitFields(view, deleted, gone, out);
  const between = new Set(deleted.filter((b) => keptBetween(base, seq, b, gone)));
  for (const b of between) out.notes.push({ note: "apart_kept", at: b.line.at });
  // A replaced table's rows go with it (replace.ts).
  const targets = deleted.filter(
    (b) =>
      b !== kept &&
      !between.has(b) &&
      !split.has(b.anchor) &&
      !out.replaced.has(b.anchor) &&
      !(b.block.kind === "row" && (gone.has(b.block.table) || out.replaced.has(b.block.table))),
  );
  let run: BaseEntry[] = [];
  // A block whose paragraphs new cells copy goes after the copies (cut.ts "away").
  const copied = (b: BaseEntry): boolean =>
    out.copied.has(b.anchor) ||
    (b.cells ?? []).flat().some((a) => out.copied.has(a)) ||
    (b.block.kind === "table" && rowsOf(view, seq.group, b.anchor).some(copied));
  const flush = (): void => {
    const first = run[0];
    if (first !== undefined)
      out.change(deletionKey(seq, base, first, out), {
        c: "deleted",
        anchors: run.map((b) => b.anchor),
        was: run.map((b) => b.line.at),
        ...(run.some(copied) ? { copied: true as const } : {}),
        ...struckIn(view, seq, run),
      });
    run = [];
  };
  for (const b of targets) {
    if (deletedAlone(b)) {
      if (!endsItsText(b, run)) flush();
      run.push(b);
      flush();
      continue;
    }
    if (
      b.block.kind === "table" &&
      !rowsOf(view, seq.group, b.anchor).every((r) => gone.has(r.anchor))
    ) {
      const said = `The line of {${b.anchor}} names its table: delete every row line with it to delete the table, or put it back to keep the table.`;
      const p = problem(
        tableShape(said),
        b.line.at,
        null,
        `{${b.anchor}} ${b.line.kind === "fixed" ? b.line.raw : ""}`,
      );
      out.problems.push(p);
      out.pinned.set(p, b.anchor);
      continue;
    }
    const last = run.at(-1);
    if (last !== undefined && base.slice(last.order + 1, b.order).some((x) => !gone.has(x.anchor)))
      flush();
    run.push(b);
  }
  flush();
}
