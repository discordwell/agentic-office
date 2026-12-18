// A table's rows compared with the base: a cell's words (doc.edit), written under its anchor or with none in the place
// of its row's cell, a row with no anchors (add row), a row gone (delete row), a cell more or fewer in every row at one
// place (add or delete column). A cell under an anchor the table does not have is named, not written.
import { wordEdit, type CellNode, type RowNode } from "@agentic-office/service/ao/deck";
import { beforeAfter, change, q, type At, type Change, type Problem } from "./change.ts";
import { withEmphasis } from "./emphasis.ts";

interface TableCtx {
  readonly file: string;
  readonly slide: string;
  readonly table: string;
}

/** A row's cell whose words name it in an op: its first cell with words, else its first. */
function namer(cells: readonly CellNode[]): CellNode | undefined {
  return cells.find((c) => c.anchor !== null && c.text.trim() !== "") ?? cells[0];
}

/** A cell's words as a row or column op's expect names them: its paragraphs' (` ¶ ` parts them on its line). */
const wordsOf = (cell: CellNode): string => cell.text.split(" ¶ ").join(" ");

/** The column every row gained (a cell with no anchor at one index) or lost; null when the rows say neither. */
function columnChange(
  base: readonly RowNode[],
  now: readonly RowNode[],
): { readonly add: number } | { readonly del: number } | null {
  const kept = now.filter((r) => r.cells.some((c) => c.anchor !== null));
  if (kept.length === 0) return null;
  const width = base[0]?.cells.length ?? 0;
  const added = kept.map((r) => r.cells.findIndex((c) => c.anchor === null));
  if (
    kept.every((r) => r.cells.length === width + 1) &&
    added.every((k) => k === added[0] && k >= 0)
  )
    return { add: added[0] ?? 0 };
  if (!kept.every((r) => r.cells.length === width - 1)) return null;
  const byAnchor = new Map(
    base.flatMap((r) => r.cells.map((c, i) => [c.anchor ?? "", i] as const)),
  );
  const lost = new Set(
    kept.map((r) => {
      const idx = new Set(r.cells.map((c) => byAnchor.get(c.anchor ?? "") ?? -1));
      return [...Array(width).keys()].find((i) => !idx.has(i)) ?? -1;
    }),
  );
  return lost.size === 1 ? { del: [...lost][0] ?? 0 } : null;
}

/**
 * The base cell a kept row's cell with no anchor stands in for: the one at its column, in a row of the base's width,
 * that no line names now; null for any other.
 */
function ownCell(
  base: readonly RowNode[],
  row: RowNode,
  k: number,
  present: ReadonlySet<string>,
): string | null {
  const named = new Set(row.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor])));
  const was = base.find((b) => b.cells.some((x) => x.anchor !== null && named.has(x.anchor)));
  if (was === undefined || was.cells.length !== row.cells.length) return null;
  const own = was.cells[k]?.anchor ?? null;
  return own === null || present.has(own) ? null : own;
}

/** Each cell's changed words; a cell whose anchor is none of the table's is named, not written. */
function cellEdits(
  c: TableCtx,
  base: readonly RowNode[],
  now: readonly RowNode[],
  out: Change[],
  problems: Problem[],
): void {
  const old = new Map(base.flatMap((r) => r.cells.map((x) => [x.anchor ?? "", x.text] as const)));
  const present = new Set(
    now.flatMap((r) => r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor]))),
  );
  for (const r of now)
    for (const [k, x] of r.cells.entries()) {
      const at = { file: c.file, line: r.line };
      if (x.anchor !== null && !old.has(x.anchor)) {
        problems.push({
          at,
          why: `{${x.anchor}} is no cell of this table: leave the cell's own anchor, or none`,
        });
        continue;
      }
      const anchor = x.anchor ?? ownCell(base, r, k, present);
      const before = anchor === null ? undefined : old.get(anchor);
      if (anchor === null || before === undefined || before === x.text) continue;
      if (before === "")
        out.push(
          change(
            at,
            `{${anchor}}: ${q(x.text)}`,
            "doc.insert",
            { anchor, where: "start", blocks: [{ text: x.text }] },
            [anchor],
            c.slide,
          ),
        );
      else out.push(...cellEdit(c, at, anchor, [before, x.text], problems));
    }
}

const PARA = " ¶ ";
const countOf = (text: string, part: string): number => {
  let n = 0;
  for (let at = text.indexOf(part); at >= 0; at = text.indexOf(part, at + 1)) n++;
  return n;
};

/**
 * A cell's changed words: one edit, or in a cell of several paragraphs (` ¶ ` in its line) one edit a paragraph,
 * since an edit's words stay inside one paragraph. A cell whose paragraphs are more or fewer is named.
 */
function cellEdit(
  c: TableCtx,
  at: At,
  anchor: string,
  [before, after]: readonly [string, string],
  problems: Problem[],
): Change[] {
  const what = `{${anchor}}: ${beforeAfter(before, after)}`;
  if (!before.includes(PARA) && !after.includes(PARA))
    return withEmphasis(at, anchor, c.slide, [before, after], [
      change(at, what, "doc.edit", { anchor, ...wordEdit(before, after) }, [anchor], c.slide),
    ]);
  const [olds, news] = [before.split(PARA), after.split(PARA)];
  // An edit stays inside one paragraph, so a cell keeps its count of them.
  if (olds.length !== news.length) {
    problems.push({
      at,
      why: `{${anchor}} holds ${olds.length} paragraphs, each after a ¶, and a save keeps that count: write ${olds.length}, an empty one where you want none`,
    });
    return [];
  }
  return olds.flatMap((o, i) => {
    const e = wordEdit(o, news[i] ?? "");
    if (e === null || e.expect.trim() === "") return [];
    const earlier = olds.slice(0, i).join(PARA);
    const total = countOf(before, e.expect);
    const occurrence =
      total < 2 ? {} : { occurrence: countOf(earlier, e.expect) + (e.occurrence ?? 1) };
    return [
      change(
        at,
        what,
        "doc.edit",
        { anchor, expect: e.expect, replace: e.replace, exact: true, ...occurrence },
        [anchor],
        c.slide,
      ),
    ];
  });
}

function columnOps(
  c: TableCtx,
  base: readonly RowNode[],
  now: readonly RowNode[],
  col: NonNullable<ReturnType<typeof columnChange>>,
  out: Change[],
): void {
  const top = base[0];
  const at: At = { file: c.file, line: now[0]?.line ?? null };
  if ("del" in col) {
    const cell = top?.cells[col.del];
    if (cell?.anchor == null) return;
    out.push(
      change(
        at,
        `column ${col.del + 1} deleted`,
        "deck.table",
        { deleteColumn: cell.anchor, expect: wordsOf(cell) },
        [cell.anchor],
        c.slide,
      ),
    );
    return;
  }
  const kept = now.filter((r) => r.cells.some((x) => x.anchor !== null));
  const cells = kept.map((r) => r.cells[col.add]?.text ?? "");
  const beside = col.add === 0 ? top?.cells[0] : top?.cells[col.add - 1];
  if (beside?.anchor == null) return;
  const where = col.add === 0 ? "before" : "after";
  out.push(
    change(
      at,
      `column added ${where} {${beside.anchor}}: ${q(cells.join(" / "))}`,
      "deck.table",
      { addColumn: cells, [where]: beside.anchor, expect: wordsOf(beside) },
      [beside.anchor],
      c.slide,
    ),
  );
}

function rowOps(
  c: TableCtx,
  base: readonly RowNode[],
  now: readonly RowNode[],
  out: Change[],
): void {
  const present = new Set(
    now.flatMap((r) => r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor]))),
  );
  for (const r of base) {
    const cell = namer(r.cells);
    if (cell?.anchor == null || r.cells.some((x) => x.anchor !== null && present.has(x.anchor)))
      continue;
    out.push(
      change(
        { file: c.file, line: r.line },
        `row deleted: ${q(r.cells.map((x) => x.text).join(" | "))}`,
        "deck.table",
        { deleteRow: cell.anchor, expect: wordsOf(cell) },
        [cell.anchor],
        c.slide,
      ),
    );
  }
  // Rows added after one row go in from the bottom up, so each lands under the row above it.
  const afters: Change[] = [];
  now.forEach((r, k) => {
    if (r.cells.some((x) => x.anchor !== null)) return;
    const above = now
      .slice(0, k)
      .reverse()
      .find((x) => x.cells.some((y) => y.anchor !== null));
    const below = now.slice(k + 1).find((x) => x.cells.some((y) => y.anchor !== null));
    const ref = namer((above ?? below)?.cells ?? []);
    if (ref?.anchor == null) return;
    const where = above === undefined ? "before" : "after";
    const cells = r.cells.map((x) => x.text);
    const ch = change(
      { file: c.file, line: r.line },
      `row added: ${q(cells.join(" | "))}`,
      "deck.table",
      { addRow: cells, [where]: ref.anchor, expect: wordsOf(ref) },
      [ref.anchor],
      c.slide,
    );
    if (where === "after") afters.unshift(ch);
    else out.push(ch);
  });
  out.push(...afters);
}

export function tableChanges(
  c: TableCtx,
  base: readonly RowNode[],
  now: readonly RowNode[],
  problems: Problem[],
): Change[] {
  const out: Change[] = [];
  cellEdits(c, base, now, out, problems);
  const col = columnChange(base, now);
  const width = base[0]?.cells.length ?? 0;
  const ragged = now.some(
    (r) => r.cells.some((x) => x.anchor !== null) && r.cells.length !== width,
  );
  if (col !== null) columnOps(c, base, now, col, out);
  else if (ragged)
    problems.push({
      at: { file: c.file, line: now.find((r) => r.cells.length !== width)?.line ?? null },
      why: `the rows of {${c.table}} no longer have ${width} cells each: add or delete one cell at the same place in every row, which adds or deletes a column`,
    });
  rowOps(c, base, now, out);
  return out;
}
