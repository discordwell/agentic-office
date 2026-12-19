// The body's last paragraph goes only when the save writes a paragraph after it; else the core empties it, since a
// story always ends with a paragraph (core/ops/plan.ts). When the agent's last line stays where it was and every block
// after it in the base goes, and the agent moved the last paragraph elsewhere, that line moves after it, so the last
// paragraph is deleted and not emptied (the last line kept its place).
import type { BaseView } from "./base.ts";
import { rebuildable } from "./moves.ts";
import type { Seq, Sink } from "./seq.ts";

export function lastLineMoves(view: BaseView, seq: Seq, out: Sink): void {
  if (seq.group !== "body") return;
  const e = seq.entries.at(-1);
  const b = e?.base;
  if (e === undefined || b === null || b === undefined || e.refused || e.relocated !== undefined)
    return;
  const blocks = view.groups.get(seq.group) ?? [];
  const last = blocks.at(-1)?.block;
  if (
    last === undefined ||
    !seq.movedAway.has(last.anchor) ||
    !("text" in last) ||
    last.inCell !== null
  )
    return;
  if (!("text" in b.block) || b.block.inCell !== null || rebuildable(view, e) !== null) return;
  const stays = new Set(
    seq.entries.flatMap((x) =>
      x.base === null || x.relocated !== undefined ? [] : [x.base.anchor],
    ),
  );
  if (blocks.slice(b.order + 1).some((x) => stays.has(x.anchor))) return;
  e.base = null;
  e.moved = true;
  e.from = b;
  seq.movedAway.add(b.anchor);
  out.notes.push({ note: "moved_as_delete_insert", at: e.line.at });
}
