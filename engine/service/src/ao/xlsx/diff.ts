// A sheet's file against its layout: each line the agent changed, added or removed, as the edits a save writes. A
// cell line removed empties its cell, a row line removed deletes its row, a `+ |` line inserts a row below the row
// line above it, and the lines right under an insert line fill the lines it adds (new-lines.ts). The value after a
// formula's arrow is computed: a change there alone is no edit.
import { columnLetters, formatA1, type Area, type ValueInput } from "@agentic-office/types";
import { blockOf } from "./blocks.ts";
import {
  arrowHolds,
  beyond,
  coverOf,
  emptied,
  grownFrom,
  keepsDigits,
  movedTo,
  narrowed,
  problem,
  rowCellText,
  same,
  within,
  type Ctx,
} from "./diff-ctx.ts";
import { onNote, type Note } from "./diff-note.ts";
import { expectOf, type Collected, type SheetEdit } from "./edits.ts";
import { factRefusal } from "./facts.ts";
import { onFilterLine } from "./filter-line.ts";
import { laterLines } from "./later-lines.ts";
import { keyed, lineKey, namesAdded, newKey, newLinesOf, onNewLine, stayNote } from "./new-lines.ts";
import { filledByLine, fillParts, rowLines } from "./own-values.ts";
import { parseSheet, type Parsed } from "./parse.ts";
import { blockAbove, looksFromAbove } from "./row-below.ts";
import { cellKey, rowKey, type Placed, type SheetLayout } from "./sheet.ts";
import { typed, unescaped, writtenPart } from "./text.ts";

type Of<K extends Placed["kind"]> = Extract<Placed, { readonly kind: K }>;

const a1 = (r: Area): string => formatA1(r, null);

/**
 * `→` marks a cell a range line fills. A changed or new range line writes it; under an unchanged one, the cell takes
 * that line's formula alone.
 */
function arrowed(c: Ctx, p: Parsed, at: string, before: string, after: string): void {
  const cover = coverOf(c, at);
  if (cover === undefined) {
    problem(
      c,
      p,
      `${at}: ${after}`,
      `→ marks a cell that a range line's formula fills, and no range line covers ${at}: write a value or a formula there, or a range line over it`,
    );
    return;
  }
  if (cover.changed) return;
  c.edits.push({
    kind: "fill",
    sheet: c.sheet,
    range: at,
    formula: movedTo(cover.formula, cover.area, at),
    expect: null,
    from: { file: c.path, lines: [p.line], before, after },
  });
}

function setCell(c: Ctx, p: Parsed, at: string, before: string, after: string): void {
  if (same(before, after)) return;
  if (after.startsWith("→")) return arrowed(c, p, at, before, after);
  const t = typed(after);
  if (t.kind === "problem") return problem(c, p, `${at}: ${after}`, t.why);
  const value: ValueInput = t.value;
  if (typeof value === "number" && keepsDigits(c, at, before, after, value)) return;
  const formula = typeof value === "string" && value.startsWith("=");
  c.edits.push({
    kind: "set",
    sheet: c.sheet,
    at,
    value,
    expect: (before.startsWith("→") ? arrowHolds(c.base, at) : null) ?? expectOf(before),
    departure: !formula,
    from: { file: c.path, lines: [p.line], before, after },
  });
}

function onCell(c: Ctx, p: Extract<Parsed, { kind: "cell" }>): void {
  const e = c.base.entries.get(p.key);
  // A cell a range line holds at the layout reads as that line's formula there, so cells the layout joined into one
  // range line can be written back as cells of their own.
  const before =
    e?.kind === "cell"
      ? e.text
      : (rowCellText(c.base, p.row, p.col) ?? arrowHolds(c.base, p.key) ?? "");
  setCell(c, p, p.key, before, p.text);
}

function onRange(c: Ctx, p: Extract<Parsed, { kind: "range" }>): void {
  const e = c.base.entries.get(p.key) as Of<"range"> | undefined;
  const before = e?.kind === "range" ? e.formula : "";
  if (e?.kind === "range" && same(before, p.text)) return;
  const from = { file: c.path, lines: [p.line], before, after: p.text };
  const text = writtenPart(p.text);
  if (text === "" || !text.startsWith("=")) return setRange(c, p, p.area, text, from);
  const formula = unescaped(text);
  const expect = e === undefined ? null : unescaped(before);
  // A block takes one formula as Excel fills one over a selection: each column gets it moved to its top cell.
  for (const col of columnsOf(p.area)) {
    const own = movedTo(formula, p.area, a1(col));
    const held = e === undefined ? grownFrom(c, col, own) : undefined;
    const parts = held === undefined ? [col] : beyond(col, held);
    for (const part of parts.flatMap((a) => fillParts(c, a, { area: p.area, formula })))
      c.edits.push({
        kind: "fill",
        sheet: c.sheet,
        range: a1(part),
        formula: movedTo(own, col, a1(part)),
        expect,
        from,
      });
  }
}

/** A one-row or one-column area as it is; a block as its columns, left to right. */
const columnsOf = (a: Area): Area[] =>
  a.top === a.bottom
    ? [a]
    : Array.from({ length: a.right - a.left + 1 }, (_, k) => ({
        ...a,
        left: a.left + k,
        right: a.left + k,
      }));

/** Every cell of `area` set to one typed value, or emptied. */
function setRange(c: Ctx, p: Parsed, area: Area, text: string, from: SheetEdit["from"]): void {
  const t = typed(text);
  if (t.kind === "problem") return problem(c, p, `${a1(area)}: ${text}`, t.why);
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++)
      c.edits.push({
        kind: "set",
        sheet: c.sheet,
        at: cellKey(row, col),
        value: t.value,
        expect: null,
        departure: true,
        from,
      });
}

function onRow(c: Ctx, p: Extract<Parsed, { kind: "row" }>): void {
  const e = c.base.entries.get(rowKey(p.row));
  const above = blockAbove(c, p.row);
  const left = e?.kind === "row" ? e.left : (blockOf(c.base.blocks, p.row) ?? above)?.left ?? 1;
  const was = e?.kind === "row" ? e.cells : [];
  if (above !== undefined) looksFromAbove(c, p, above);
  for (let k = 0; k < Math.max(was.length, p.cells.length); k++) {
    // A cell the file names on its own line is that line's: a row line written before a save took the cell in
    // lacks it, and would empty it.
    if (c.named.has(cellKey(p.row, left + k))) continue;
    if (filledByLine(c, p.row, left + k, p.cells[k] ?? "")) continue;
    setCell(c, p, cellKey(p.row, left + k), was[k] ?? "", p.cells[k] ?? "");
  }
}

/** `+ |` lines in a run: rows inserted together below the row line above them; false when it inserts none. */
function onNewRows(
  c: Ctx,
  run: Extract<Parsed, { kind: "new_row" }>[],
  after: number | null,
): boolean {
  const first = run[0];
  if (first === undefined) return false;
  if (after === null) {
    problem(
      c,
      first,
      "+ |",
      "a `+ |` line inserts a row below the row line above it, and this one has none above it",
    );
    return false;
  }
  const left = blockOf(c.base.blocks, after)?.left ?? 1;
  const values: Record<string, ValueInput>[] = [];
  for (const p of run) {
    const row: Record<string, ValueInput> = {};
    for (const [k, cell] of p.cells.entries()) {
      if (cell === "" || cell.startsWith("→")) continue;
      const t = typed(cell);
      if (t.kind === "problem") {
        problem(c, p, cell, t.why);
        return false;
      }
      row[columnLetters(left + k)] = t.value;
    }
    values.push(row);
  }
  c.edits.push({
    kind: "insert",
    sheet: c.sheet,
    axis: "rows",
    after,
    count: run.length,
    values,
    header: null,
    formula: null,
    numberFormat: null,
    from: {
      file: c.path,
      lines: run.map((p) => p.line),
      before: "",
      after: run.map((p) => `+ | ${p.cells.join(" | ")}`).join("\n"),
    },
  });
  return true;
}

function onStructure(c: Ctx, p: Extract<Parsed, { kind: "structure" }>, text: string): void {
  const from = { file: c.path, lines: [p.line], before: "", after: text };
  const o = p.op;
  if (o.verb === "delete")
    c.edits.push({
      kind: "delete",
      sheet: c.sheet,
      axis: o.axis,
      first: o.first,
      last: o.last,
      from,
    });
  else c.edits.push({ kind: "insert", sheet: c.sheet, ...o, values: null, from });
}

/** A base line's text as the receipt quotes it. */
const lineText = (e: Placed): string =>
  e.kind === "row" ? e.cells.join(" | ") : e.kind === "range" ? e.formula : e.text;

/** The base lines no line of the file holds now: emptied cells and ranges, deleted rows and notes. */
function removed(c: Ctx): void {
  const rows: Of<"row">[] = [];
  for (const [key, e] of c.base.entries) {
    if (c.seen.has(key)) continue;
    const from = { file: c.path, lines: [e.line], before: lineText(e), after: "" };
    if (e.kind === "cell" && e.text !== "")
      c.edits.push({
        kind: "set",
        sheet: c.sheet,
        at: key,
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
        from,
      });
    else if (e.kind === "row") rows.push(e);
    else if (e.kind === "range")
      problem(
        c,
        { kind: "blank", line: e.line },
        `${key}: ${e.formula}`,
        `the line of ${key}'s column formula was removed and is kept: to empty the column, write \`${key}:\` with nothing after the colon`,
      );
  }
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
      },
    });
}

const runsOf = (rows: readonly Of<"row">[]): Of<"row">[][] =>
  rows
    .toSorted((a, b) => a.row - b.row)
    .reduce<Of<"row">[][]>((out, e) => {
      const last = out.at(-1);
      if (last !== undefined && (last.at(-1)?.row ?? 0) + 1 === e.row) last.push(e);
      else out.push([e]);
      return out;
    }, []);

const keyOf = (p: Parsed): string | null => (keyed(p) ? lineKey(p) : null);

/**
 * The sheet's head line and a block's heading: they say where the lines are, and a save lays them out anew. One
 * that differs is a copy from before the last save, never an edit to refuse.
 */
const LAYOUT_HEAD =
  /^(?:# [^:]+: (?:empty|[A-Z]+\d+(?::[A-Z]+\d+)?, \d+ cells? with content)|## [A-Z]+\d+:[A-Z]+\d+: a row a line\b.*)$/u;

/** One line that is not a row's or a new row's. */
function onLine(c: Ctx, p: Parsed, text: string, heads: ReadonlySet<string>): void {
  if (p.kind === "cell") onCell(c, p);
  else if (p.kind === "range") onRange(c, p);
  else if (p.kind === "note") onNote(c, p);
  else if (p.kind === "structure") onStructure(c, p, text);
  else if (p.kind === "unknown") problem(c, p, p.text, p.why);
  else if (p.kind === "fact" && !heads.has(p.text) && !LAYOUT_HEAD.test(p.text))
    if (!onFilterLine(c, p)) problem(c, p, p.text, factRefusal(p.text));
}

export function sheetEdits(
  path: string,
  sheet: string,
  base: SheetLayout,
  text: string,
  rounded: Ctx["rounded"],
): Collected {
  const parsed = parseSheet(text);
  const lines = text.replace(/\n$/u, "").split("\n");
  const nl = newLinesOf(parsed, base, lines);
  const ranges = parsed.flatMap((p) => {
    if (p.kind !== "range" || nl.fills.has(p.line)) return [];
    const e = base.entries.get(p.key);
    const changed = e?.kind !== "range" || !same(e.formula, p.text);
    return [{ area: p.area, formula: unescaped(writtenPart(p.text)), changed }];
  });
  const c: Ctx = {
    path,
    sheet,
    base,
    edits: [],
    problems: [],
    notes: nl.stays.map((s) => stayNote(path, s, nl)),
    rounded,
    seen: new Set(),
    ranges,
    rows: rowLines(parsed, nl.fills),
    named: new Set(
      parsed.flatMap((p) => (p.kind === "cell" && !nl.fills.has(p.line) ? [p.key] : [])),
    ),
  };
  const heads = new Set(base.text.split("\n").filter((l) => l.startsWith("#")));
  let lastRow: number | null = null;
  let run: Extract<Parsed, { kind: "new_row" }>[] = [];
  let held: [Note, number][] = [];
  const flush = (): void => {
    const ok = onNewRows(c, run, lastRow);
    for (const [n, k] of held)
      if (ok) {
        const under = { axis: "rows", after: lastRow ?? 0 } as const;
        onNote(c, n, { under, at: cellKey(under.after + k, n.col) });
      }
      else problem(c, n, lines[n.line - 1] ?? "", "the `+ |` line above it inserts no row");
    [run, held] = [[], []];
  };
  for (const p of parsed) {
    const line = lines[p.line - 1] ?? "";
    if (p.kind === "new_row") {
      run.push(p);
      continue;
    }
    // A note under a `+ |` line is that new row's, unless it names the row above, whose notes it may have pushed down.
    if (p.kind === "note" && run.length > 0 && p.row !== lastRow) {
      held.push([p, run.length]);
      continue;
    }
    if (p.kind !== "note") flush();
    const [name, fills] = [keyOf(p), nl.fills.get(p.line)];
    const key = name === null || fills === undefined ? name : newKey(fills, name);
    if (key !== null && c.seen.has(key)) {
      problem(c, p, line, `a second line for ${name}: only the first is read`);
      continue;
    }
    if (key !== null) c.seen.add(key);
    if (fills !== undefined && keyed(p)) onNewLine(c, p, fills);
    else if (namesAdded(c, nl, p, line)) continue;
    else if (p.kind !== "row") onLine(c, p, line, heads);
    else {
      if (lastRow !== null && p.row < lastRow)
        problem(c, p, line, "rows are not moved by moving their lines: this row stays where it is");
      lastRow = Math.max(lastRow ?? 0, p.row);
      onRow(c, p);
    }
  }
  flush();
  laterLines(c);
  removed(c);
  return { edits: c.edits, problems: c.problems, notes: c.notes };
}
