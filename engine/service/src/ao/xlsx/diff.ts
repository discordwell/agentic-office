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
import { onNote, type Note } from "./diff-note.ts";
import { expectOf, type Collected, type Problem, type SheetEdit } from "./edits.ts";
import { factRefusal } from "./facts.ts";
import { onFilterGone, onFilterLine } from "./filter-line.ts";
import { ownFact } from "./layout-lines.ts";
import { laterLines } from "./later-lines.ts";
import { listsBeside, type Unwritten } from "./lists-beside.ts";
import { namedTwice } from "./named-twice.ts";
import { onHiddenGone, onHiddenLine } from "./hidden-lines.ts";
import { onMergeLine, onMergesGone } from "./merge-line.ts";
import { boldSigns } from "./bold-signs.ts";
import { linksParted } from "./links.ts";
import { keyed, laidOut, lineKey, namesAdded, newKey, onNewLine, stayNote } from "./new-lines.ts";
import { headRead, headsOf } from "./own-lines.ts";
import { filledByLine, fillParts, leftToLine, rowLines } from "./own-values.ts";
import { inDeletedLines } from "./in-deleted.ts";
import { headedRows, headings, parseSheet, type Parsed } from "./parse.ts";
import { rowDoubt, rowNumbers } from "./row-numbers.ts";
import { pastInserts, readAsNew, rowInserts } from "./past-inserts.ts";
import { underNoInsert } from "./no-insert.ts";
import { nobodyWrote } from "./nobody-wrote.ts";
import { newRowsNote, onNewRows, type NewRow } from "./plus-rows.ts";
import {
  blockAbove,
  lineLeft,
  looksFromAbove,
  looksFromCells,
  numberFromAbove,
  rangeFromAbove,
} from "./row-below.ts";
import { overOwn } from "./rows-renumbered.ts";
import { partsMisfit } from "./side-by-side.ts";
import { splitMerges } from "./split-merges.ts";
import { removed } from "./removed.ts";
import { readBack, ROW_MOVED } from "./read-back.ts";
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
  if (t.kind === "problem") return problem(c, p, `${at}: ${after}`, t.why);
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
  const left = lineLeft(c, p.row);
  const over = blockAbove(c, p.row);
  // A row of a list typed beside the block that ends above it is no row of that block.
  const above = over !== undefined && over.left <= left && left <= over.right ? over : undefined;
  const was = e?.kind === "row" ? e.cells : [];
  if (above !== undefined) looksFromAbove(c, p, above);
  else looksFromCells(c, p);
  for (let k = 0; k < Math.max(was.length, p.cells.length); k++) {
    // A cell the file names on its own line is that line's: a row line written before a save took the cell in
    // lacks it, and would empty it. Of two contents typed in one save the later line's is, and is said (later-lines.ts).
    const [key, text] = [cellKey(p.row, left + k), p.cells[k] ?? ""];
    const own = c.named.get(key);
    const before = was[k] ?? shownAt(c, p.row, left + k);
    if (own !== undefined && (own.line < p.line || text === "" || own.text === "" || [before, own.text].some((t) => same(t, text)) || same(before, own.text))) continue;
    if (filledByLine(c, p.row, left + k, p.cells[k] ?? "")) continue;
    if (leftToLine(c, p.row, left + k, was[k] ?? "", p.cells[k] ?? "")) continue;
    // A row line where the folder showed cell lines is read against them, as the cells hold what they showed.
    setCell(c, p, cellKey(p.row, left + k), was[k] ?? shownAt(c, p.row, left + k), p.cells[k] ?? "");
  }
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

/** One line that is not a row's or a new row's. */
function onLine(c: Ctx, p: Parsed, text: string, heads: ReadonlySet<string>): void {
  if (p.kind === "cell") onCell(c, p);
  else if (p.kind === "range") onRange(c, p);
  else if (p.kind === "note") onNote(c, p);
  else if (p.kind === "structure") onStructure(c, p, text);
  else if (p.kind === "sort")
    c.sorts.push({ sheet: c.sheet, ask: p.ask, from: { file: c.path, lines: [p.line], before: "", after: text.trim() } });
  else if ((p.kind === "unknown" || p.kind === "fact") && (onHiddenLine(c, p) || onMergeLine(c, p) || onFilterLine(c, p))) return;
  else if (p.kind === "unknown") problem(c, p, p.text, p.why);
  else if (p.kind === "fact" && !ownFact(p.text, heads)) {
    const why = factRefusal(p.text);
    // The writer's own words ask for nothing: the save says what becomes of them and writes the rest.
    if (why === null)
      c.notes.push(
        `${c.path} line ${p.line}, ${p.text}: kept by no save, as the folder is laid out again from the workbook; words to keep go in a cell, or in a note on one`,
      );
    else problem(c, p, p.text, why);
  }
}

/** The lines of a list no save writes, as the receipt names them: the first, with the others of the same reason. */
function notWritten(path: string, { lines, why }: Unwritten, text: readonly string[]): Problem {
  const [first = 0, ...also] = lines.map((l) => l.p.line);
  return { file: path, line: first, text: (text[first - 1] ?? "").trim(), why, second: true, ...(also.length === 0 ? {} : { also }) };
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
  const { doubt } = rowNumbers(read, base);
  const unread = new Set<Parsed>(doubt.flatMap((run) => run.lines.map((l) => l.p)));
  const lists = listsBeside(read.filter((p) => !unread.has(p)), base);
  const under = underNoInsert(path, headRead(lists.parsed, base, sheet), base, lines);
  const back = readBack(path, sheet, under.parsed, base);
  const { parsed, nl, problems } = namedTwice(path, sheet, back.parsed, base, lines);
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
    edits: [...back.edits],
    problems: [
      ...doubt.map((run) => rowDoubt(path, run)),
      ...lists.refused.map((x) => notWritten(path, x, lines)),
      ...under.problems,
      ...back.problems,
      ...problems,
    ],
    notes: [...back.notes, ...nl.stays.map((s) => stayNote(path, s, nl))],
    sorts: [],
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
    under: headedRows(parsed),
  };
  const heads = headsOf(base);
  let lastRow: number | null = null;
  let run: NewRow[] = [];
  let held: [Note, number][] = [];
  const over = overOwn(parsed, base);
  const flush = (): void => {
    const after = lastRow ?? 0;
    const fit = run.filter((p) => !tooWide(c, p, after));
    const ok = onNewRows(c, fit, lastRow, run);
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
    if (p.kind === "note" && run.length > 0 && newRowsNote(p.row, lastRow, run.length, base)) {
      held.push([p, run.length]);
      continue;
    }
    if (p.kind !== "note") flush();
    const [name, fills] = [keyOf(p), nl.fills.get(p.line)];
    const key = name === null || fills === undefined ? name : newKey(fills, name);
    // Under an insert line it is the new row's.
    const own = fills === undefined ? over.get(p) : undefined;
    if (own !== undefined) {
      const why = `${name}'s own line is line ${own}, and this one is not written over it: a new row goes in as \`+ | …\`, under the line of the row above it`;
      c.problems.push({ file: path, line: p.line, text: line, why, second: true });
      continue;
    }
    if (key !== null && c.seen.has(key)) {
      const why = `a second line for ${name}: only the first is read`;
      c.problems.push({ file: path, line: p.line, text: line, why, second: true });
      continue;
    }
    if (key !== null) c.seen.add(key);
    const misfit = p.kind === "range" && !laidOut(p, base) ? partsMisfit(p.text, p.area) : null;
    if (misfit !== null) {
      problem(c, p, line.trim(), misfit);
      continue;
    }
    if (fills !== undefined && keyed(p)) onNewLine(c, p, fills, nl);
    else if (namesAdded(c, nl, p, line)) continue;
    else if (p.kind !== "row") onLine(c, p, line, heads);
    else {
      if (lastRow !== null && p.row < lastRow)
        problem(c, p, line, ROW_MOVED);
      lastRow = Math.max(lastRow ?? 0, p.row);
      if (!tooWide(c, p, p.row)) onRow(c, p);
    }
  }
  flush();
  laterLines(c, parsed, lines);
  removed(c);
  onFilterGone(c, lines);
  onHiddenGone(c, lines);
  onMergesGone(c, lines);
  wordsTaken(c, writtenWhole(c));
  inDeletedLines(c);
  splitMerges(c);
  nobodyWrote(c, read, parsed.filter((p) => !nl.fills.has(p.line)));
  const bold = boldSigns(c.edits);
  return { edits: linksParted(bold.edits), problems: c.problems, notes: [...c.notes, ...bold.notes], sorts: c.sorts };
}
