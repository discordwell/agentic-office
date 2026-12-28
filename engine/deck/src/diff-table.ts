// A table's rows compared with the base: a cell's words (doc.edit), written under its anchor or with none in the place
// of its row's cell, a row with no anchors (add row), a row gone (delete row), rows in a new order (move row,
// row-order.ts), cells more or fewer in every row at the same places (add or delete columns). A row whose cells are
// another table's is moved here: added with their words and looks, and deleted there once it is (waits.ts). A cell
// under an anchor the table does not have is named, not written.
import { matchText } from "@agentic-office/contracts/marks";
import {
  allPieces,
  type CellNode,
  type PieceNode,
  type RowNode,
  type SlideDoc,
} from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { cellsKey, type CopiedCells } from "./repeats.ts";
import { statesFollowed, type Reworded } from "./cell-look.ts";
import { inOp, movedLook, rowLook, type Own } from "./row-look.ts";
import { rowsUnnamed } from "./rows-again.ts";
import type { CodedColumn } from "./states.ts";
import { rowMoves } from "./row-order.ts";
import { reordered } from "./column-order.ts";
import { cellEdit } from "./cell-paras.ts";
import { bandsOf, nextTurn, turnsAgain } from "./row-bands.ts";
import { addedColours } from "./diff-cells.ts";
import { rowsNow, sameRows } from "./table-entries.ts";

/** A table cell of the base: its table's anchor, the file it is in and its words. */
export interface CellBase {
  readonly table: string;
  readonly file: string;
  readonly text: string;
}

/** Each table cell of the base's slides, by anchor. */
export const cellsOf = (
  docs: readonly { readonly file: string; readonly doc: SlideDoc }[],
): Map<string, CellBase> =>
  new Map(
    docs.flatMap(({ file, doc }) =>
      allPieces(doc.pieces).flatMap((p) =>
        p.rows.flatMap((r) =>
          r.cells.flatMap((x) =>
            x.anchor === null ? [] : [[x.anchor, { table: p.anchor ?? "", file, text: x.text }] as const],
          ),
        ),
      ),
    ),
  );

/**
 * Each cell anchor on a row line of the slides' files, with the anchor of the piece whose block the line is in: a
 * table's, or another's whose rows a save does not read ("" for a new piece's or a line not read).
 */
export const cellsUnder = (docs: readonly SlideDoc[]): Map<string, string> =>
  new Map(
    docs.flatMap((doc) => {
      const strays = doc.strays.flatMap((s) => (s.piece === undefined ? [] : [s.piece]));
      return allPieces([...doc.pieces, ...strays]).flatMap((p) =>
        p.rows.flatMap((r) =>
          r.cells.flatMap((y) =>
            y.anchor === null ? [] : [[y.anchor, p.anchor ?? ""] as const],
          ),
        ),
      );
    }),
  );

interface TableCtx {
  readonly file: string;
  readonly slide: string;
  readonly table: string;
  /** The table's line and rows in the base, and as the folder holds them now. */
  readonly piece: PieceNode;
  readonly now: PieceNode;
  readonly cells: ReadonlyMap<string, CellBase>;
  readonly cellsNow: ReadonlyMap<string, string>;
  /** The anchors that stand on lines where none is read: their rows stay. */
  readonly typed: ReadonlySet<string>;
  /** The cells a new row's or column's were copied from with their anchors (repeats.ts). */
  readonly copied: CopiedCells;
  /** The columns of the deck's tables whose cells' colours go with their words. */
  readonly coded: readonly CodedColumn[];
}

/** A row moved here from another table: its cells' anchors, each cell's own or null, and the table they are of. */
interface MovedIn {
  readonly from: CellBase;
  readonly anchors: readonly string[];
  readonly own: readonly (string | null)[];
}

/** A row line whose anchored cells are all of one other table in the base: a row moved here from that table. */
function movedIn(c: TableCtx, r: RowNode): MovedIn | null {
  const anchors = r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor]));
  const from = c.cells.get(anchors[0] ?? "");
  if (from === undefined || from.table === c.table) return null;
  const own = r.cells.map((x) => x.anchor);
  return anchors.every((a) => c.cells.get(a)?.table === from.table) ? { from, anchors, own } : null;
}

/** A row's cell whose words name it in an op: its first cell with words, else its first. */
const namer = (cells: readonly CellNode[]): CellNode | undefined =>
  cells.find((c) => c.anchor !== null && c.text.trim() !== "") ?? cells[0];

/** A cell's words as a row or column op's expect names them, as the file holds them: no marks, its paragraphs joined. */
const wordsOf = (cell: CellNode): string => matchText(cell.text.split(" ¶ ").join(" "));

/** The indices of a row's cells with no anchor, joined: where its new cells are. */
const newAt = (r: RowNode): number[] => r.cells.flatMap((c, i) => (c.anchor === null ? [i] : []));

/**
 * The columns every row gained (cells with no anchor at the same places in each row) or lost (the same base columns
 * gone from each), by their place: in the rows now for an add, in the base for a delete; null when the rows say
 * neither.
 */
function columnChange(
  base: readonly RowNode[],
  now: readonly RowNode[],
): { readonly add: readonly number[] } | { readonly del: readonly number[] } | null {
  const kept = now.filter((r) => r.cells.some((c) => c.anchor !== null));
  const length = kept[0]?.cells.length ?? 0;
  if (kept.length === 0 || !kept.every((r) => r.cells.length === length)) return null;
  const width = base[0]?.cells.length ?? 0;
  if (length > width) {
    const at = newAt(kept[0] ?? { cells: [], line: 0 });
    const same = kept.every((r) => newAt(r).join() === at.join());
    return same && at.length === length - width ? { add: at } : null;
  }
  if (length === width) return null;
  const byAnchor = new Map(
    base.flatMap((r) => r.cells.map((c, i) => [c.anchor ?? "", i] as const)),
  );
  const lost = kept.map((r) => {
    const idx = new Set(r.cells.map((c) => byAnchor.get(c.anchor ?? "") ?? -1));
    return [...Array(width).keys()].filter((i) => !idx.has(i));
  });
  const first = lost[0] ?? [];
  const same = lost.every((l) => l.join() === first.join());
  return same && first.length === width - length ? { del: first } : null;
}

/** Each cell's changed words, those it writes returned; a cell whose anchor is none of the table's is named, not written. */
function cellEdits(
  c: TableCtx,
  base: readonly RowNode[],
  now: readonly RowNode[],
  out: Change[],
  problems: Problem[],
): Reworded[] {
  const reworded: Reworded[] = [];
  const old = new Map(base.flatMap((r) => r.cells.map((x) => [x.anchor ?? "", x.text] as const)));
  for (const r of rowsNow(base, now))
    for (const x of r.cells) {
      const at = { file: c.file, line: r.line };
      if (x.anchor !== null && !old.has(x.anchor)) {
        problems.push({
          at,
          why: `{${x.anchor}} is no cell of this table: leave the cell's own anchor, or none`,
          holds: [x.anchor],
        });
        continue;
      }
      const { anchor } = x;
      const before = anchor === null ? undefined : old.get(anchor);
      if (anchor === null || before === undefined || before === x.text) continue;
      const edits = cellEdit(at, anchor, c.slide, [before, x.text]);
      if (edits.length === 0) continue;
      out.push(...edits.map((e) => ({ ...e, carries: [anchor] })));
      reworded.push({ at, anchor, before, after: x.text });
    }
  return reworded;
}

function columnOps(
  c: TableCtx,
  base: readonly RowNode[],
  now: readonly RowNode[],
  col: NonNullable<ReturnType<typeof columnChange>>,
  asked: ReturnType<typeof addedColours>,
  out: Change[],
): void {
  const top = base[0];
  const at: At = { file: c.file, line: now[0]?.line ?? null };
  if ("del" in col) {
    for (const d of col.del) {
      const cell = top?.cells[d];
      if (cell?.anchor == null) continue;
      out.push(
        change(
          at,
          `column ${d + 1} deleted`,
          "deck.table",
          { deleteColumn: cell.anchor, expect: wordsOf(cell) },
          [cell.anchor],
          c.slide,
        ),
      );
    }
    return;
  }
  // The column goes in while the rows stand as the base has them, one that goes or is moved included, so its cells go in
  // that order, "" for a row whose line is gone.
  const kept = base.map((r) => {
    const own = new Set(r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor])));
    return now.find((n) => n.cells.some((x) => x.anchor !== null && own.has(x.anchor))) ?? null;
  });
  // Each new column goes beside the base column before it, or before the first; several beside one go in so that
  // each lands in its place: those after it from the last, those before the first from the first.
  const adds = col.add.map((k) => {
    const left = k - col.add.filter((x) => x < k).length;
    return { k, where: left === 0 ? "before" : "after", beside: top?.cells[left === 0 ? 0 : left - 1] };
  });
  const ordered = [
    ...adds.filter((x) => x.where === "before"),
    ...adds.filter((x) => x.where === "after").reverse(),
  ];
  // A column not written keeps the cell typed in every row, so each row's line stays as written.
  const rows: At = { ...at, lines: kept.flatMap((r) => (r === null ? [] : [r.line])) };
  // The words of a cell the column goes beside are the ones this save has written there by then.
  const words = new Map(now.flatMap((r) => r.cells.map((x) => [x.anchor, x] as const)));
  const named = inOp(kept.map((r) => (r === null ? {} : asked(now.indexOf(r), null))));
  for (const { k, where, beside } of ordered) {
    if (beside?.anchor == null) continue;
    const cells = kept.map((r) => r?.cells[k]?.text ?? "");
    // A column copied with its anchors looks as the one it copies.
    const copied = kept.map((r) => (r === null ? undefined : (c.copied.get(cellsKey(c.file, r.line))?.[k] ?? null)));
    const some = copied.find((a) => a !== undefined && a !== null);
    const from = copied.map((a) => (a === undefined ? some : a));
    const like = from.every((a) => a !== undefined && a !== null) ? { like: from } : {};
    out.push(
      change(
        rows,
        `column added ${where} {${beside.anchor}}: ${q(cells.join(" / "))}`,
        "deck.table",
        { addColumn: cells, [where]: beside.anchor, expect: wordsOf(words.get(beside.anchor) ?? beside), ...like, ...named },
        [beside.anchor],
        c.slide,
      ),
    );
  }
}

/** A row's deletion; one whose cells are on another piece's line now waits for that line (waits.ts). */
function rowDeleted(c: TableCtx, r: RowNode, cell: CellNode, anchor: string): Change {
  const elsewhere = r.cells.flatMap((x) =>
    x.anchor !== null && (c.cellsNow.get(x.anchor) ?? c.table) !== c.table ? [x.anchor] : [],
  );
  const d = change(
    { file: c.file, line: r.line },
    `row deleted: ${q(r.cells.map((x) => x.text).join(" | "))}`,
    "deck.table",
    { deleteRow: anchor, expect: wordsOf(cell) },
    [anchor],
    c.slide,
    elsewhere.length > 0 ? "" : null,
  );
  return elsewhere.length > 0 ? { ...d, waits: elsewhere } : d;
}

function rowOps(
  c: TableCtx,
  base: readonly RowNode[],
  now: readonly RowNode[],
  moved: ReadonlyMap<number, MovedIn>,
  asked: ReturnType<typeof addedColours>,
  /** The base's columns this save deletes, by their place: a row that goes too is named by a cell of another. */
  lost: readonly number[],
  out: Change[],
): void {
  const present = new Set(
    now.flatMap((r) => r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor]))),
  );
  for (const r of base) {
    const cell = namer(r.cells.filter((_, k) => !lost.includes(k)));
    if (cell?.anchor == null || r.cells.some((x) => x.anchor !== null && (present.has(x.anchor) || c.typed.has(x.anchor))))
      continue;
    out.push(rowDeleted(c, r, cell, cell.anchor));
  }
  // Rows that stay go to their lines' order before rows are added beside them.
  out.push(...rowMoves(c, base, now));
  // Rows added after one row go in from the bottom up, so each lands under the row above it.
  const afters: Change[] = [];
  const bands = now.some((r) => r.cells.every((x) => x.anchor === null)) ? bandsOf(c, c.coded) : null;
  const likes = new Map<number, string | null>();
  now.forEach((r, k) => {
    if (r.cells.some((x) => x.anchor !== null)) return;
    const above = now
      .slice(0, k)
      .reverse()
      .find((x) => x.cells.some((y) => y.anchor !== null));
    const below = now.slice(k + 1).find((x) => x.cells.some((y) => y.anchor !== null));
    const near = above ?? below;
    const ref = namer(near?.cells ?? []);
    if (near === undefined || ref?.anchor == null) return;
    const where = above === undefined ? "before" : "after";
    const cells = r.cells.map((x) => x.text);
    const from = moved.get(r.line);
    const whence =
      from === undefined ? "" : `, moved from {${from.from.table}} in ${from.from.file}`;
    const named = r.cells.map((_, i) => asked(k, from?.own[i] ?? null));
    // After the last row, one that takes its turn and then one as that last row, and so on.
    const taken = bands !== null && below === undefined && (k - now.indexOf(near)) % 2 === 1 ? nextTurn(bands, near) : null;
    const at = { where, stay: present, others: c.coded, named, turn: taken ?? undefined };
    // The cells this row's were moved or copied from, with their words there.
    const cellsAs = (own: readonly (string | null)[]): Own[] =>
      own.map((anchor) => ({ anchor, text: c.cells.get(anchor ?? "")?.text ?? "" }));
    const copies = c.copied.get(cellsKey(c.file, r.line));
    const look =
      from === undefined
        ? rowLook(c, near, cells, { ...at, copies: copies === undefined ? undefined : cellsAs(copies) })
        : movedLook(c, near, cells, cellsAs(from.own), at);
    const { said, then, ...looks } = look;
    likes.set(r.line, looks.like === undefined ? ref.anchor : (looks.like[0] ?? null));
    const row = change(
      { file: c.file, line: r.line },
      `row added: ${q(cells.join(" | "))}${whence}${said === "" ? "" : `, ${said}`}`,
      "deck.table",
      { addRow: cells, [where]: ref.anchor, expect: wordsOf(ref), ...looks },
      [ref.anchor],
      c.slide,
    );
    const added = then === "" ? row : { ...row, then };
    const ch = from === undefined ? added : { ...added, carries: from.anchors };
    if (where === "after") afters.unshift(ch);
    else out.push(ch);
  });
  out.push(...afters);
  const then = turnsAgain(c, c.coded, now, likes);
  const last = out.findLastIndex((x) => x.at.line !== null && ["addRow", "deleteRow", "moveRow"].some((k) => k in x.op));
  const at = out[last];
  if (then !== "" && at !== undefined && at.then === undefined) out[last] = { ...at, then };
}

export function tableChanges(
  c: TableCtx,
  base: readonly RowNode[],
  written: readonly RowNode[],
  problems: Problem[],
): Change[] {
  const out: Change[] = [];
  if (sameRows(base, written)) return out;
  const unread = [...reordered(c, base, written), ...rowsUnnamed(c, base, written)];
  if (unread.length > 0) {
    problems.push(...unread);
    return out;
  }
  // A row moved here is a new row of its words, each cell in the look it had there.
  const moved = new Map<number, MovedIn>();
  const now = written.map((r) => {
    const m = movedIn(c, r);
    if (m === null) return r;
    moved.set(r.line, m);
    return { ...r, cells: r.cells.map((x) => ({ ...x, anchor: null })) };
  });
  const reworded = cellEdits(c, base, now, out, problems);
  const col = columnChange(base, now);
  const width = base[0]?.cells.length ?? 0;
  // A row of a table made with rows of several lengths has as many cells as it had.
  const had = new Map(base.flatMap((r) => r.cells.map((x) => [x.anchor, r.cells.length] as const)));
  const short = now.find((r) => r.cells.some((x) => x.anchor !== null && (had.get(x.anchor) ?? width) !== r.cells.length));
  const asked = addedColours({ base: c.piece, now: c.now });
  if (col !== null) columnOps(c, base, now, col, asked, out);
  else if (short !== undefined)
    problems.push({
      at: { file: c.file, line: short.line },
      why: `the rows of {${c.table}} no longer have ${width} cells each: add cells, or delete them, at the same places in every row, each place a column`,
    });
  out.push(...statesFollowed({ ...c, others: c.coded }, reworded));
  rowOps(c, base, now, moved, asked, col !== null && "del" in col ? col.del : [], out);
  return out;
}
