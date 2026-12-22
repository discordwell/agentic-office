// The layout's lines no line of the sheet file holds now: a cell line removed empties its cell, a row line removed
// deletes its row, a note's line removed deletes the note. A row whose line is gone while cell lines of the same save
// name its cells was written again as cell lines, as a script that writes a sheet cell by cell leaves it: those lines
// are the row's new form, so the row stays and a save never both writes a cell and deletes its row. A block written
// back so, its heading gone too, is written whole by its cell lines at the addresses they give: a row of it they leave
// out is emptied and stays, since deleting it would move every line under it a row up. A sheet written back whole so
// (whole.ts) empties each cell no line names, and deletes no row.
import { formatA1, type Area } from "@agentic-office/types";
import { blockOf } from "./blocks.ts";
import { arrowHolds, beyond, coverOf, within, type Ctx } from "./diff-ctx.ts";
import { expectOf, type SheetEdit } from "./edits.ts";
import { ownInRow } from "./own-values.ts";
import { inRowLine, lineLeft } from "./row-below.ts";
import { cellKey, type Placed } from "./sheet.ts";
import { unescaped } from "./text.ts";
import { namedRows, writtenWhole } from "./whole.ts";

type Row = Extract<Placed, { readonly kind: "row" }>;

/** A layout line's text as the receipt quotes it. */
const lineText = (e: Placed): string =>
  e.kind === "row" ? e.cells.join(" | ") : e.kind === "range" ? e.formula : e.text;

/** A row's cells that show a value of their own: not empty, no `→`, by address. */
const ownCells = (e: Row): [string, string][] =>
  e.cells.flatMap((t, k): [string, string][] =>
    t.trim() === "" || t.trimStart().startsWith("→") ? [] : [[cellKey(e.row, e.left + k), t]],
  );

/** A row's cells that no line names or covers, with their text in its line. */
const unnamedCells = (c: Ctx, e: Row): [string, string][] =>
  e.cells.flatMap((t, k): [string, string][] => {
    const at = cellKey(e.row, e.left + k);
    return t.trim() === "" || c.named.has(at) || coverOf(c, at) !== undefined ? [] : [[at, t]];
  });

/** Each cell of the row that no line names or covers, emptied. */
function emptiedCells(c: Ctx, e: Row): void {
  for (const [at, text] of unnamedCells(c, e))
    c.edits.push({
      kind: "set",
      sheet: c.sheet,
      at,
      value: null,
      expect: text.trimStart().startsWith("→") ? arrowHolds(c.base, at) : expectOf(text),
      departure: true,
      from: { file: c.path, lines: [e.line], before: text, after: "", gone: true },
    });
}

/**
 * A row written as cell lines: a cell of it that no line names or covers keeps what it holds, and the receipt says so
 * with the line that would empty it.
 */
function rewritten(c: Ctx, e: Row): void {
  const kept = ownCells(e).filter(([at]) => !c.named.has(at) && coverOf(c, at) === undefined);
  const [first] = kept;
  if (first === undefined) return;
  const cells = kept.map(([at, t]) => `${at} ("${t}")`).join(", ");
  const keep = kept.length === 1 ? "keeps what it holds" : "keep what they hold";
  c.notes.push(
    `${c.path}: ${cells} ${keep}, as cell lines now write row ${e.row} and none names ${kept.length === 1 ? "it" : "them"}: to empty one, write \`${first[0]}:\` with nothing after the colon`,
  );
}

/**
 * A row no cell line names, whose line is gone with its block's heading while cell lines name other rows of that
 * block: the block was written back as cell lines, which give each cell its address as the save leaves it.
 */
function leftOut(c: Ctx, e: Row, named: ReadonlySet<number>): boolean {
  if (c.headed.some((a) => a.top <= e.row && e.row <= a.bottom)) return false;
  const b = blockOf(c.base.blocks, e.row);
  return b !== undefined && [...named].some((row) => b.top <= row && row <= b.bottom);
}

/** A run of rows left out of a block written back as cell lines: each cell emptied, the receipt saying so. */
function emptiedRows(c: Ctx, run: readonly Row[]): void {
  const [first, last] = [run[0], run.at(-1)];
  if (first === undefined || last === undefined) return;
  for (const e of run) emptiedCells(c, e);
  const b = blockOf(c.base.blocks, first.row);
  const block = b === undefined ? "their block" : `the block ${formatA1(b, null)}`;
  const rows = first === last ? `${first.row}` : `${first.row} to ${last.row}`;
  const [what, them] = first === last ? [`row ${rows} is`, "it"] : [`rows ${rows} are`, "them"];
  c.notes.push(
    `${c.path}: ${what} emptied, not deleted, as cell lines now write ${block} and none names ${them}, so the cells under ${them} stay at the addresses their lines give: to delete ${them}, write \`delete rows ${rows}\``,
  );
}

/**
 * The cells of `area` the save leaves holding what they hold: none named on a cell line of its own, shows a value or
 * formula of its own in its row's line, is set or emptied by another line of the save, or is in a row it deletes or
 * empties.
 */
function unwritten(c: Ctx, area: Area, cleared: ReadonlySet<number>): string[] {
  const set = new Set(
    c.edits.flatMap((e) => (e.kind === "set" && e.sheet === c.sheet ? [e.at] : [])),
  );
  const out: string[] = [];
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const at = cellKey(row, col);
      if (!cleared.has(row) && !c.named.has(at) && !ownInRow(c, row, col) && !set.has(at))
        out.push(at);
    }
  return out;
}

/** A column formula's line removed: the cells the save leaves keep its formula, and the receipt names them. */
function columnKept(c: Ctx, e: Extract<Placed, { kind: "range" }>, cleared: ReadonlySet<number>): void {
  const left = unwritten(c, e.area, cleared);
  const size = (e.area.bottom - e.area.top + 1) * (e.area.right - e.area.left + 1);
  if (left.length === 0) return;
  const cells =
    left.length === size
      ? "is kept"
      : `is kept in ${left.join(", ")}, as other lines of the save write the rest`;
  c.problems.push({
    file: c.path,
    line: e.line,
    text: `${e.key}: ${e.formula}`,
    why: `the line of ${e.key}'s column formula was removed and ${cells}: to empty the column, write \`${e.key}:\` with nothing after the colon`,
    anew: true,
  });
}

const runsOf = (rows: readonly Row[]): Row[][] =>
  rows
    .toSorted((a, b) => a.row - b.row)
    .reduce<Row[][]>((out, e) => {
      const last = out.at(-1);
      if (last !== undefined && (last.at(-1)?.row ?? 0) + 1 === e.row) last.push(e);
      else out.push([e]);
      return out;
    }, []);

/** The rows the file's delete lines delete. */
const lineDeletes = (c: Ctx): Set<number> =>
  new Set(
    c.edits.flatMap((e) =>
      e.kind === "delete" && e.axis === "rows"
        ? Array.from({ length: e.last - e.first + 1 }, (_, k) => e.first + k)
        : [],
    ),
  );

/**
 * A range line written over fewer cells, `C14:C263` now `C14:C163`: the cells it no longer covers are emptied, as its
 * words say, and its new range takes the formula it now holds.
 */
function narrowed(c: Ctx, area: Area, from: SheetEdit["from"]): boolean {
  const now = c.ranges.find((r) => within(r.area, area));
  if (now === undefined) return false;
  for (const part of beyond(area, now.area)) emptied(c, part, from);
  return true;
}

/** Whether another line of the file says what the cell holds: its own, another range line, or its row's, but by a `→`. */
function saidElsewhere(c: Ctx, row: number, col: number): boolean {
  const at = cellKey(row, col);
  if (c.named.has(at) || coverOf(c, at) !== undefined) return true;
  const text = inRowLine(c, row, col) ? c.rows.get(row)?.[col - lineLeft(c, row)] : undefined;
  return text !== undefined && !text.trimStart().startsWith("→");
}

/**
 * The cells of a range line's area emptied, each expected to hold the formula the line filled it with; a cell
 * another line writes is that line's, which reads it against the formula.
 */
function emptied(c: Ctx, area: Area, from: SheetEdit["from"]): void {
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const at = cellKey(row, col);
      if (saidElsewhere(c, row, col)) continue;
      c.edits.push({
        kind: "set",
        sheet: c.sheet,
        at,
        value: null,
        expect: arrowHolds(c.base, at),
        departure: true,
        from,
      });
    }
}

/**
 * The base lines no line of the file holds now: emptied cells and ranges, deleted or emptied rows and notes. A row a
 * delete line deletes too is deleted once, by that line.
 */
export function removed(c: Ctx): void {
  const gone = [...c.base.entries.values()].filter((e) => !c.seen.has(e.key));
  const named = namedRows(c);
  const byLine = lineDeletes(c);
  const unnamed = gone.filter(
    (e): e is Row => e.kind === "row" && !named.has(e.row) && !byLine.has(e.row),
  );
  const whole = writtenWhole(c);
  const kept = unnamed.filter((e) => leftOut(c, e, named));
  const rows = unnamed.filter((e) => !kept.includes(e));
  const cleared = new Set([...unnamed.map((e) => e.row), ...byLine]);
  const columns: Extract<Placed, { kind: "range" }>[] = [];
  for (const e of gone) {
    const from = { file: c.path, lines: [e.line], before: lineText(e), after: "", gone: true } as const;
    // A cell line written again as a cell of its row's line, or under a range line, is that line's.
    if (e.kind === "cell" && (inRowLine(c, e.row, e.col) || coverOf(c, e.key) !== undefined)) continue;
    else if (e.kind === "cell" && e.text !== "")
      c.edits.push({
        kind: "set",
        sheet: c.sheet,
        at: e.key,
        value: null,
        expect: expectOf(e.text),
        departure: true,
        from,
      });
    // A range line the file now holds within a longer one, `C2:C40` written `C2:C90`, was replaced, not removed.
    else if (e.kind === "range" && c.ranges.some((r) => within(e.area, r.area))) continue;
    else if (e.kind === "range" && narrowed(c, e.area, from)) continue;
    else if (e.kind === "range" && !e.column) emptied(c, e.area, from);
    else if (e.kind === "note")
      c.edits.push({
        kind: "note",
        sheet: c.sheet,
        at: cellKey(e.row, e.col),
        text: null,
        expect: unescaped(e.text),
        ...(e.link === true ? { link: true } : {}),
        from,
      });
    else if (e.kind === "row" && named.has(e.row)) (whole ? emptiedCells : rewritten)(c, e);
    else if (e.kind === "range") columns.push(e);
  }
  for (const run of runsOf(kept)) emptiedRows(c, run);
  // Last, as the lines above may empty a column's cells.
  for (const e of columns) columnKept(c, e, cleared);
  for (const run of runsOf(rows))
    c.edits.push({
      kind: "delete",
      sheet: c.sheet,
      axis: "rows",
      first: run[0]?.row ?? 0,
      last: run.at(-1)?.row ?? 0,
      from: {
        file: c.path,
        lines: run.map((e) => e.line),
        before: run.map((e) => `${e.row} | ${e.cells.join(" | ")}`).join("\n"),
        after: "",
        gone: true,
      },
    });
}
