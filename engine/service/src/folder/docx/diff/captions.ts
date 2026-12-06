// A caption keeps with the table below it (and in Word a table's caption ended page 6 with its table on page 7). Word
// sets keep with next on a caption it puts above a table; a save sets it on each caption above a table, after the
// save's first change in its sequence, that lacks it.
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import type { Seq } from "./seq.ts";

export function keepCaptions(view: BaseView, seq: Seq, out: Collect): void {
  const captions = new Set(view.base.captions ?? []);
  const first = seq.entries[0]?.line.at ?? null;
  const last = seq.entries.at(-1)?.line.at ?? null;
  if (captions.size === 0 || first === null || last === null) return;
  const changed = out.firstBetween(out.key(first), out.key(last) + 1);
  if (changed === null) return;
  seq.entries.forEach((e, i) => {
    const anchor = e.base?.anchor;
    const table = seq.entries[i + 1]?.base;
    if (anchor === undefined || !captions.has(anchor) || e.refused || out.names(anchor)) return;
    if (table?.block.kind !== "table" || out.names(table.anchor)) return;
    const key = out.key(e.line.at);
    if (key <= changed) return;
    out.change(key, {
      c: "format",
      anchor,
      at: e.line.at,
      ops: [{ op: "set_paragraph", anchor, keepWithNext: true }],
    });
    out.notes.push({ note: "caption_kept", at: e.line.at });
  });
}
