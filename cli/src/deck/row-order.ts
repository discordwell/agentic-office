// A table's rows that stay, their lines put in a new order: the fewest rows are moved (deck.table moveRow), each beside
// the row above it in its new order, or before the first row that keeps its place, so the others keep theirs. A moved
// row keeps its cells, their words, fills and all, as the engine moves the row whole; only a table's marked header is a
// place, whose look the row now first takes, and the receipt says which row that is.
import { matchText } from "@agentic-office/contracts/marks";
import type { CellNode, PieceNode, RowNode } from "@agentic-office/service/ao/deck";
import { change, q, type Change } from "./change.ts";
import { kindOf } from "./facts.ts";

interface OrderCtx {
  readonly file: string;
  readonly slide: string;
  /** The table's line in the base and now. */
  readonly piece: PieceNode;
  readonly now: PieceNode;
}

const words = (row: RowNode): string => q(row.cells.map((x) => x.text).join(" | "));
const unheaded = (p: PieceNode): boolean => p.facts.some((f) => kindOf(f) === "header");

/** The anchor of a row's cell an op names it by, and the cell's words as the save leaves them. */
function named(row: RowNode, was: ReadonlyMap<string, string>): CellNode | undefined {
  const cells = row.cells.filter((c) => c.anchor !== null && c.text.trim() !== "");
  // Words a save edits first (doc.edit goes before deck.table): a cell they leave as it was names the row as both read it.
  return cells.find((c) => was.get(c.anchor ?? "") === c.text) ?? cells[0] ?? row.cells[0];
}

/** The indices of a longest run of `seq` that rises, in order. */
function rising(seq: readonly number[]): Set<number> {
  const best = seq.map(() => 1);
  const prev = seq.map(() => -1);
  seq.forEach((v, k) => {
    for (let j = 0; j < k; j++)
      if ((seq[j] ?? 0) < v && (best[j] ?? 0) + 1 > (best[k] ?? 0)) {
        best[k] = (best[j] ?? 0) + 1;
        prev[k] = j;
      }
  });
  const out = new Set<number>();
  for (let k = best.indexOf(Math.max(0, ...best)); k >= 0; k = prev[k] ?? -1) out.add(k);
  return out;
}

/** The moves that put the rows of `base` that are in `now` in `now`'s order. */
export function rowMoves(c: OrderCtx, base: readonly RowNode[], now: readonly RowNode[]): Change[] {
  const at = new Map(
    base.flatMap((r, k) => r.cells.flatMap((x) => (x.anchor === null ? [] : [[x.anchor, k] as const]))),
  );
  const was = new Map(
    base.flatMap((r) => r.cells.flatMap((x) => (x.anchor === null ? [] : [[x.anchor, x.text] as const]))),
  );
  const staying = now.flatMap((r) => {
    const k = r.cells.map((x) => at.get(x.anchor ?? "")).find((x) => x !== undefined);
    return k === undefined ? [] : [{ row: r, k }];
  });
  const keep = rising(staying.map((s) => s.k));
  const firstKept = staying.find((_, i) => keep.has(i))?.row;
  const [top] = staying;
  // The table's header row is the one that stands first: another there now takes the old one's look (header-place.ts).
  const crowned =
    top === undefined || top.k === 0 || top.row !== now[0] || !staying.some((s) => s.k === 0) || unheaded(c.piece) || unheaded(c.now)
      ? ""
      : `; the table's header row is now ${words(top.row)}, in the header's look`;
  const saidBy = staying.findIndex((s, i) => !keep.has(i) && (s.k === 0 || s === top));
  return staying.flatMap(({ row }, i) => {
    if (keep.has(i)) return [];
    const [where, by] = i > 0 ? ["after", staying[i - 1]?.row] : ["before", firstKept];
    const cell = named(row, was);
    const ref = by === undefined ? undefined : named(by, was);
    if (cell?.anchor == null || ref?.anchor == null) return [];
    return [
      change(
        { file: c.file, line: row.line },
        `row moved ${where} the row of ${q(ref.text)}: ${words(row)}${i === saidBy ? crowned : ""}`,
        "deck.table",
        { moveRow: cell.anchor, [where]: ref.anchor, expect: matchText(cell.text.split(" ¶ ").join(" ")) },
        [cell.anchor],
        c.slide,
      ),
    ];
  });
}
