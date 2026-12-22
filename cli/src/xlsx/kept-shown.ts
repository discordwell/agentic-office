// What the cells of a kept line show. The save that kept it may have changed what they are worked out from, so each cell
// of it that the agent left as the folder showed it takes what the folder shows there now, and so does a value that
// stands after the → of a formula the agent changed, the old formula's. Kept as it stood, the next save would read the
// old value as one typed there.
import {
  cellKey,
  formulaPart,
  headedRows,
  keyed,
  listsBeside,
  mapped,
  parseSheet,
  rowKey,
  type Headed,
  type Keyed,
  type SheetEdit,
  type SheetLayout,
} from "@agentic-office/service/ao/xlsx";

/** A sheet as the folder showed it, as the save left it, and the inserts and deletes between the two. */
export interface Turned {
  readonly was: SheetLayout;
  readonly laid: SheetLayout;
  readonly made: readonly SheetEdit[];
}

/** The text a layout shows in a cell, in its row's line or on its own; null where it shows none for it alone. */
function shownAt(l: SheetLayout, row: number, col: number): string | null {
  const r = l.entries.get(rowKey(row));
  if (r?.kind === "row" && col >= r.left) return r.cells[col - r.left] ?? "";
  const c = l.entries.get(cellKey(row, col));
  return c?.kind === "cell" ? c.text : null;
}

/** A text up to the value after its →, and that value; null where it has none. */
function valued(text: string): { readonly head: string; readonly value: string } | null {
  const formula = text.startsWith("=") ? formulaPart(text) : "";
  const arrow = /^\s*→\s*/u.exec(text.slice(formula.length))?.[0];
  if (arrow === undefined) return null;
  const head = formula + arrow;
  return { head, value: text.slice(head.length) };
}

/** `mine` with the value after its → as `now` has it, where it is the one that stood after `old`'s. */
function revalued(mine: string, old: string, now: string): string {
  const [m, o, n] = [valued(mine), valued(old), valued(now)];
  return m === null || n === null || m.value !== o?.value ? mine : `${m.head}${n.value}`;
}

/** Whose cell of the row `old` a row line's cell is, by its place: its own, or that of the → value the agent moved. */
function placeOf(own: string, k: number, old: readonly string[]): number {
  if (!own.startsWith("→") || own === old[k]) return k;
  const from = old.indexOf(own);
  return from < 0 ? k : from;
}

/**
 * The line `text`, which stood as `x` in the agent's file under heading `h` and is kept at the numbers the save left,
 * with what its cells show now.
 */
export function shownAnew(text: string, x: Keyed, h: Headed | undefined, { was, laid, made }: Turned): string {
  const [q] = parseSheet(text);
  if ((x.kind === "cell" || x.kind === "range") && q?.kind === x.kind) {
    const [old, now] = [ownLine(was, x.key), ownLine(laid, q.key)];
    const next = old === null || now === null ? q.text : revalued(q.text, old, now);
    return next === q.text ? text : text.replace(q.text, () => next);
  }
  if (x.kind !== "row" || q?.kind !== "row") return text;
  const e = was.entries.get(rowKey(x.row));
  const [left, held] = e?.kind === "row" ? [e.left, e.cells] : [h?.left ?? 1, []];
  const cells = q.cells.map((mine, k) => {
    const own = x.cells[k] ?? "";
    const col = left + placeOf(own, k, held);
    const to = mapped(col, "cols", made);
    const [old, now] = [shownAt(was, x.row, col), to === null ? null : shownAt(laid, q.row, to)];
    if (old === null || now === null) return mine;
    // A formula the save's inserts moved stands without a value (kept-at.ts).
    const moved = mine.startsWith("=") && valued(mine) === null;
    return own === old && !moved ? now : revalued(mine, old, now);
  });
  return cells.every((c, k) => c === q.cells[k]) ? text : `${q.row} |${cells.map((c) => ` ${c}`).join(" |")}`;
}

/** The text of the line a layout holds for a cell or a range, its values with it; null where it holds none. */
function ownLine(l: SheetLayout, key: string): string | null {
  const e = l.entries.get(key);
  const p = e === undefined ? undefined : parseSheet(l.text.split("\n")[e.line - 1] ?? "")[0];
  return p?.kind === "cell" || p?.kind === "range" ? p.text : null;
}

/**
 * A sheet's file kept whole as the agent wrote it, `text`, with what the cells of each of its lines show now; a line of
 * a list typed beside another's rows stands as written.
 */
export function wholeAnew(text: string, was: SheetLayout, laid: SheetLayout): string {
  const { parsed } = listsBeside(parseSheet(text), was);
  const heads = headedRows(parsed);
  const lines = text.split("\n");
  for (const x of parsed)
    if (keyed(x) && !(x.kind === "cell" && x.of !== undefined)) lines[x.line - 1] = shownAnew(lines[x.line - 1] ?? "", x, x.kind === "row" ? heads.get(x.row) : undefined, { was, laid, made: [] });
  return lines.join("\n");
}
