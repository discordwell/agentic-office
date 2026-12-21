// A sheet's file against its layout: each line the agent changed, added or removed, as the edits a save writes. A
// cell line removed empties its cell, a row line removed deletes its row, a `+ |` line inserts a row below the row
// line above it, and the lines right under an insert line fill the lines it adds (new-lines.ts). The value after a
// formula's arrow is computed: a change there alone is no edit.
import { columnLetters, formatA1, type Area, type ValueInput } from "@agentic-office/types";
import { arrowed, markLeftOff } from "./arrows.ts";
import { blockOf } from "./blocks.ts";
import {
  arrowHolds,
  arrowSame,
  beyond,
  coverOf,
  grownFrom,
  keepsDigits,
  movedTo,
  problem,
  rowCellText,
  same,
  type Ctx,
} from "./diff-ctx.ts";
import { FORMS_LINE } from "./column-forms.ts";
import { onNote, type Note } from "./diff-note.ts";
import { expectOf, type Collected, type SheetEdit } from "./edits.ts";
import { factRefusal } from "./facts.ts";
import { onFilterLine } from "./filter-line.ts";
import { laterLines } from "./later-lines.ts";
import { keyed, lineKey, namesAdded, newKey, newLinesOf, onNewLine, stayNote } from "./new-lines.ts";
import { filledByLine, fillParts, leftToLine, rowLines } from "./own-values.ts";
import { inDeletedLines } from "./in-deleted.ts";
import { STILL_LINE } from "./kept-at.ts";
import { headedLefts, headings, parseSheet, type Parsed } from "./parse.ts";
import { pastInserts, readAsNew, rowInserts } from "./past-inserts.ts";
import {
  blockAbove,
  lineLeft,
  looksFromAbove,
  looksFromCells,
  numberFromAbove,
  rangeFromAbove,
} from "./row-below.ts";
import { rowForm } from "./row-form.ts";
import { removed } from "./removed.ts";
import { renumberedBack } from "./renumbered.ts";
import { wordsTaken, writtenWhole } from "./whole.ts";
import { tooWide } from "./wide-row.ts";
import { cellKey, rowKey, type Placed, type SheetLayout } from "./sheet.ts";
import { numberIn, typed, unescaped, writtenPart } from "./text.ts";

type Of<K extends Placed["kind"]> = Extract<Placed, { readonly kind: K }>;

const a1 = (r: Area): string => formatA1(r, null);

function setCell(c: Ctx, p: Parsed, at: string, before: string, given: string): void {
  const after = markLeftOff(c, p, at, given);
  if (same(before, after) || arrowSame(c, at, before, after)) return;
  if (after.startsWith("→")) return arrowed(c, p, at, before, after);
  const t = typed(after, at);
  if (t.kind === "problem") return problem(c, p, `${at}: ${after}`, `${t.why}${rowForm(c, t.lines)}`);
  const value: ValueInput = t.value;
  const n = numberIn(value);
  if (n !== null && keepsDigits(c, at, before, after, n)) return;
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
  if (before === "" && (formula || typeof value === "number")) numberFromAbove(c, p, at);
}

/**
 * What the layout shows in a cell: its cell line's text, its row line's cell, or else the formula a range line holds
 * there, so cells the layout joined into one range line can be written back as cells of their own.
 */
function shownAt(c: Ctx, row: number, col: number): string {
  const key = cellKey(row, col);
  const e = c.base.entries.get(key);
  return e?.kind === "cell" ? e.text : (rowCellText(c.base, row, col) ?? arrowHolds(c.base, key) ?? "");
}

function onCell(c: Ctx, p: Extract<Parsed, { kind: "cell" }>): void {
  setCell(c, p, p.key, shownAt(c, p.row, p.col), p.text);
}

function onRange(c: Ctx, p: Extract<Parsed, { kind: "range" }>): void {
  const past = pastInserts(c, p);
  if (past === null) onLaidRange(c, p);
  else readAsNew(c, p, past, onLaidRange);
}

/** A range line whose rows are those the folder shows. */
function onLaidRange(c: Ctx, p: Extract<Parsed, { kind: "range" }>): void {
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
    for (const part of parts.flatMap((a) => fillParts(c, a, { area: p.area, formula, line: p.line })))
      c.edits.push({
        kind: "fill",
        sheet: c.sheet,
        range: a1(part),
        formula: movedTo(own, col, a1(part)),
        expect,
        from,
      });
  }
  if (e === undefined) rangeFromAbove(c, p, p.area, (row, col) => shownAt(c, row, col) === "");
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

/**
 * Every cell of `area` set to one typed value, or emptied, each against what the layout shows in it, as a cell line
 * of its own is: a cell that holds it already asks for nothing.
 */
function setRange(c: Ctx, p: Parsed, area: Area, text: string, from: SheetEdit["from"]): void {
  const t = typed(text, a1(area));
  if (t.kind === "problem") return problem(c, p, `${a1(area)}: ${text}`, t.why);
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const [at, before] = [cellKey(row, col), shownAt(c, row, col)];
      if (same(before, text)) continue;
      c.edits.push({
        kind: "set",
        sheet: c.sheet,
        at,
        value: t.value,
        expect: (before.startsWith("→") ? arrowHolds(c.base, at) : null) ?? expectOf(before),
        departure: true,
        from: { ...from, before },
      });
      if (before === "" && typeof t.value === "number") numberFromAbove(c, p, at);
    }
}

function onRow(c: Ctx, p: Extract<Parsed, { kind: "row" }>): void {
  const e = c.base.entries.get(rowKey(p.row));
  const above = blockAbove(c, p.row);
  const left = lineLeft(c, p.row);
  const was = e?.kind === "row" ? e.cells : [];
  if (above !== undefined) looksFromAbove(c, p, above);
  else looksFromCells(c, p);
  for (let k = 0; k < Math.max(was.length, p.cells.length); k++) {
    // A cell the file names on its own line is that line's: a row line written before a save took the cell in
    // lacks it, and would empty it.
    if (c.named.has(cellKey(p.row, left + k))) continue;
    if (filledByLine(c, p.row, left + k, p.cells[k] ?? "")) continue;
    if (leftToLine(c, p.row, left + k, was[k] ?? "", p.cells[k] ?? "")) continue;
    // A row line where the folder showed cell lines is read against them, as the cells hold what they showed.
    setCell(c, p, cellKey(p.row, left + k), was[k] ?? shownAt(c, p.row, left + k), p.cells[k] ?? "");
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
  const over: Extract<SheetEdit, { kind: "set" }>[] = [];
  for (const [n, p] of run.entries()) {
    const row: Record<string, ValueInput> = {};
    for (const [k, cell] of p.cells.entries()) {
      if (cell === "" || cell.startsWith("→")) continue;
      const t = typed(cell);
      if (t.kind === "problem") {
        problem(c, p, cell, t.why);
        return false;
      }
      // A cell in a column whose formula the new row takes is written over it once the row is in, as a cell line
      // under an insert line is: the insert itself takes no value there.
      if (!filledColumn(c, left + k, after)) row[columnLetters(left + k)] = t.value;
      else over.push(overFill(c, p, [after, n + 1, left + k], cell, t.value));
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
  c.edits.push(...over);
  return true;
}

/** Whether a column formula of the block runs over the rows around line `after`, so a row inserted there takes it. */
const filledColumn = (c: Ctx, col: number, after: number): boolean =>
  [...c.base.entries.values()].some(
    (e) =>
      e.kind === "range" &&
      e.column &&
      e.area.left <= col &&
      col <= e.area.right &&
      e.area.top <= after + 1 &&
      after <= e.area.bottom,
  );

/** The `n`th new row's cell in column `col` set to what its `+ |` line types, once the insert after `after` is in. */
function overFill(
  c: Ctx,
  p: Parsed,
  [after, n, col]: readonly [number, number, number],
  text: string,
  value: ValueInput,
): Extract<SheetEdit, { kind: "set" }> {
  return {
    kind: "set",
    sheet: c.sheet,
    at: cellKey(after + n, col),
    value,
    expect: null,
    departure: !(typeof value === "string" && value.startsWith("=")),
    from: { file: c.path, lines: [p.line], before: "", after: text },
    under: { axis: "rows", after },
  };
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

const keyOf = (p: Parsed): string | null => (keyed(p) ? lineKey(p) : null);

/**
 * The sheet's head line and a block's heading: they say where the lines are, and a save lays them out anew. One
 * that differs is a copy from before the last save, never an edit to refuse.
 */
const LAYOUT_HEAD =
  /^(?:# [^:]+: (?:empty|[A-Z]+\d+(?::[A-Z]+\d+)?, \d+ cells? with content)|## [A-Z]+\d+:[A-Z]+\d+: a row a line\b.*)$/u;

/** A layout's own `#` line: one it holds, its head, a column's formulas, or one it put under a kept line. */
const ownFact = (text: string, heads: ReadonlySet<string>): boolean =>
  heads.has(text) || LAYOUT_HEAD.test(text) || FORMS_LINE.test(text) || STILL_LINE.test(text);

/** One line that is not a row's or a new row's. */
function onLine(c: Ctx, p: Parsed, text: string, heads: ReadonlySet<string>): void {
  if (p.kind === "cell") onCell(c, p);
  else if (p.kind === "range") onRange(c, p);
  else if (p.kind === "note") onNote(c, p);
  else if (p.kind === "structure") onStructure(c, p, text);
  else if (p.kind === "unknown") problem(c, p, p.text, p.why);
  else if (p.kind === "fact" && !ownFact(p.text, heads))
    if (!onFilterLine(c, p)) {
      const why = factRefusal(p.text);
      // The writer's own words ask for nothing: the save says what becomes of them and writes the rest.
      if (why === null)
        c.notes.push(
          `${c.path} line ${p.line}, ${p.text}: kept by no save, as the folder is laid out again from the workbook; words to keep go in a cell, or in a note on one`,
        );
      else problem(c, p, p.text, why);
    }
}

export function sheetEdits(
  path: string,
  sheet: string,
  base: SheetLayout,
  text: string,
  rounded: Ctx["rounded"],
): Collected {
  const lines = text.replace(/\n$/u, "").split("\n");
  const read = parseSheet(text);
  const back = renumberedBack(path, read, base, newLinesOf(read, base, lines).fills);
  const parsed = back.parsed;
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
    notes: [...back.notes, ...nl.stays.map((s) => stayNote(path, s, nl))],
    rounded,
    seen: new Set(),
    ranges,
    rows: rowLines(parsed, nl.fills),
    aboveRun: new Map(),
    // Of two lines for one cell the first is read, so it is the one kept.
    named: new Map(
      parsed
        .flatMap((p) =>
          p.kind === "cell" && !nl.fills.has(p.line) ? [[p.key, { line: p.line, text: p.text }] as const] : [],
        )
        .toReversed(),
    ),
    inserts: rowInserts(parsed, nl, (row) => blockOf(base.blocks, row)?.left ?? 1),
    headed: headings(parsed),
    under: headedLefts(parsed),
  };
  const heads = new Set(base.text.split("\n").filter((l) => l.startsWith("#")));
  let lastRow: number | null = null;
  let run: Extract<Parsed, { kind: "new_row" }>[] = [];
  let held: [Note, number][] = [];
  const flush = (): void => {
    const after = lastRow ?? 0;
    const fit = run.filter((p) => !tooWide(c, p, after));
    const ok = onNewRows(c, fit, lastRow);
    for (const [n, k] of held) {
      const nth = fit.findIndex((p) => p === run[k - 1]) + 1;
      if (ok && nth > 0)
        onNote(c, n, { under: { axis: "rows", after }, at: cellKey(after + nth, n.col) });
      else problem(c, n, lines[n.line - 1] ?? "", "the `+ |` line above it inserts no row");
    }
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
      if (!tooWide(c, p, p.row)) onRow(c, p);
    }
  }
  flush();
  laterLines(c);
  removed(c);
  wordsTaken(c, writtenWhole(c));
  inDeletedLines(c);
  return { edits: c.edits, problems: c.problems, notes: c.notes };
}
