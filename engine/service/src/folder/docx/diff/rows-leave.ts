// Rows that leave their table: those below a line of text or a new table's line typed between two of its rows, a table
// of their own from there on; those of a table whose own line is left out right under another table's rows, rows of
// that one; and one moved among another table's rows or into a new table. Each is a new row there of the words its line
// has, and its old one is deleted with it or stays.
import { atomText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { isNewTableLine } from "./apart.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { isNested } from "./nested.ts";
import type { Entry, Seq } from "./seq.ts";

/** What of a row no new row of its line's words holds, in words, or null where it is words alone. */
export function moreThanWords(view: BaseView, seq: Seq, e: Entry): string | null {
  const b = e.base;
  if (b === null || b.block.kind !== "row") return "it is no row";
  const atoms = [b.line, e.line].flatMap((l) =>
    l.kind === "row" ? l.cells.flat(2).flatMap((t) => (t.t === "atom" ? [atomText(t.token)] : [])) : [],
  );
  if (atoms.length > 0) return `it holds ${[...new Set(atoms)].join(" and ")}`;
  if (seq.attach.some((a) => a.owner === b.anchor)) return "it holds a comment or a pending change";
  const words = (b.cells ?? []).flat().every((a) => {
    const block = view.base.blocks.get(a)?.block;
    return block !== undefined && "text" in block && block.pending.length + block.comments.length === 0;
  });
  return words ? null : "it holds a comment or a pending change";
}

const tableOf = (e: Entry | undefined): AnchorId | null =>
  e?.base?.block.kind === "row" ? e.base.block.table : null;

/** Row lines that leave table `t` for where they stand now; where its own line went too, `gone`, it goes with them. */
function leave(seq: Seq, rows: readonly Entry[], t: AnchorId, gone: boolean, out: Collect): void {
  for (const e of rows) {
    const b = e.base as BaseEntry;
    e.base = null;
    e.moved = true;
    e.from = b;
    seq.movedAway.add(b.anchor);
    out.follows.push([b.anchor, e.line.at], ...(gone ? [[t, e.line.at] as [AnchorId, Entry["line"]["at"]]] : []));
  }
}

/** A line that parts a table's rows where it stands between two: a new table's own line, or a new line of words. */
const parts = (e: Entry): boolean =>
  !e.refused &&
  !isNested(e) &&
  (isNewTableLine(e) ||
    (e.base === null &&
      e.line.kind === "block" &&
      (e.line.marker !== null || e.line.text.some((t) => t.t !== "text" || t.text.trim() !== ""))));

/** The rows of each table that a line parts from it, or that stand under another table with their own line gone, leave it. */
export function rowsApart(view: BaseView, seq: Seq, out: Collect): void {
  const heads = new Set<AnchorId>();
  const rowsAt = new Map<AnchorId, number[]>();
  seq.entries.forEach((e, k) => {
    if (e.base?.block.kind === "table") heads.add(e.base.anchor);
    const t = tableOf(e);
    if (t === null || isNested(e)) return;
    const at = rowsAt.get(t);
    if (at === undefined) rowsAt.set(t, [k]);
    else at.push(k);
  });
  for (const [t, at] of rowsAt) {
    const rows = at.map((k) => seq.entries[k] as Entry);
    if (rows.some((e) => e.refused)) continue;
    const above = seq.entries[(at[0] ?? 0) - 1];
    if (!heads.has(t)) {
      const fits = above?.line.kind === "row" && rows.every((e) => e.line.kind === "row" && above.line.kind === "row" && e.line.cells.length === above.line.cells.length);
      const under = above !== undefined && !isNested(above) && !above.refused && (fits || isNewTableLine(above));
      if (under && rows.every((e) => moreThanWords(view, seq, e) === null)) leave(seq, rows, t, true, out);
      continue;
    }
    const cut = at.findIndex((k, i) => i > 0 && seq.entries.slice((at[i - 1] ?? 0) + 1, k).some(parts));
    const below = rows.slice(cut);
    if (cut < 0 || below.some((e) => moreThanWords(view, seq, e) !== null)) continue;
    const line = seq.entries.slice((at[cut - 1] ?? 0) + 1, at[cut]).find(parts) as Entry;
    out.joined.push([line.line.at, (below[0] as Entry).line.at]);
    leave(seq, below, t, false, out);
  }
}
