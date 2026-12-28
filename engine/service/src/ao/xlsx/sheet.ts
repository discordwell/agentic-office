// One sheet as its folder file: `#` fact lines, then its lines in row order. A block of a data region reads a row a
// line, `12 | Ann Lee | Finance | → 46,350`, under its heading, its header row and its column formulas as range
// lines; every other cell is a cell line `B7: =SUM(B2:B6) → 1,234`, and a formula one row or one column of cells
// share is one range line `C5:N5: =B5*1.02 → 1,020 | 1,040`. A cell's note is a line under its cell's or row's line.
// Each line a save can change carries a key: the address, the range, `row 12`, `note C12`.
import { barsShown } from "./bars.ts";
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import { eachPart, type CellModel, type Hyperlink, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { blocksOf, filled, looseLooks, type Block } from "./blocks.ts";
import { formLines } from "./column-forms.ts";
import { later } from "../../core/later.ts";
import { factLines } from "./facts.ts";
import { listsSaid } from "./side-lists.ts";
import { ARROW, cellText, escaped } from "./text.ts";

export type SheetEntry =
  | { readonly kind: "cell"; readonly row: number; readonly col: number; readonly text: string }
  | {
      readonly kind: "range";
      readonly area: Area;
      readonly formula: string;
      /** A block's column formula, whose values its row lines show. */
      readonly column: boolean;
    }
  | {
      readonly kind: "row";
      readonly row: number;
      readonly left: number;
      readonly cells: readonly string[];
    }
  | {
      readonly kind: "note";
      readonly row: number;
      readonly col: number;
      readonly author: string;
      readonly text: string;
      /** The line is the cell's link, and its text where the link goes. */
      readonly link?: true;
    };

/** An entry with its key and its line in the file, from 1. */
export type Placed = SheetEntry & { readonly key: string; readonly line: number };

export interface SheetLayout {
  readonly name: string;
  readonly text: string;
  readonly entries: ReadonlyMap<string, Placed>;
  readonly blocks: readonly Block[];
  /** The rows outside blocks that hold a cell, each with the columns a row line written under it takes looks in. */
  readonly loose: ReadonlyMap<number, readonly number[]>;
  /** The `#` lines, which a save leaves as they are. */
  readonly facts: readonly string[];
  readonly merges: readonly Area[];
}

/** The layout of a sheet the file does not have yet, or of an empty one. */
export const emptyLayout = (name: string): SheetLayout => ({
  name,
  text: "",
  entries: new Map(),
  blocks: [],
  loose: new Map(),
  facts: [],
  merges: [],
});

export const cellKey = (row: number, col: number): string => `${columnLetters(col)}${row}`;
/** A line beside a cell's own: its note's, or its link's. */
interface Beside {
  readonly row: number;
  readonly col: number;
  readonly link?: true;
}
const besideWord = (p: Pick<Beside, "link">): string => (p.link === true ? "link" : "note");
export const noteKey = (p: Beside): string => `${besideWord(p)} ${cellKey(p.row, p.col)}`;
/** `note on C12`, or `link on C12`. */
export const besideAt = (p: Pick<Beside, "link">, at: string): string => `${besideWord(p)} on ${at}`;
export const rowKey = (row: number): string => `row ${row}`;
const a1 = (r: Area): string => formatA1(r, null);

/** A row line's cell text: its bars escaped, so ` | ` only parts cells. */
export const barred = (text: string): string => text.replaceAll("|", "\\|");

interface Out {
  readonly lines: string[];
  readonly entries: Placed[];
}
const put = (o: Out, text: string, entry: SheetEntry | null, key = ""): void => {
  o.lines.push(text);
  if (entry !== null) o.entries.push({ ...entry, key, line: o.lines.length });
};

/** The text a cell shows in its line: a member of another cell's array reads `→ value`. */
function textOf(c: CellModel, model: WorkbookModel): string {
  const t = cellText(c, model);
  if (c.role === "own" || c.role === "spill_anchor" || c.role === "array_master") return t;
  return `→ ${t.replace(/^'/u, "")}`;
}

/** " by Ann Lee", or in quotes for a name the line could not end otherwise (parse.ts); "" where it has none. */
function byLine(author: string): string {
  const name = author.trim();
  if (name === "") return "";
  return name.includes(": ") || name.startsWith('"') ? ` by "${name}"` : ` by ${name}`;
}

/** A row's notes, those on cells beside its block and on empty cells too. */
function noteLines(o: Out, sheet: SheetModel, row: number): void {
  for (const n of sheet.notes)
    if (n.at.row === row) {
      const entry = {
        kind: "note",
        row,
        col: n.at.col,
        author: n.author,
        text: escaped(n.text),
      } as const;
      put(o, noteText(entry), entry, noteKey(entry));
    }
}

/** Links a sheet shows a line each; past this many the rest are counted. */
const LINKS = 40;

/** Where a link goes, as its line says it: an address, or a place of the workbook after a #. */
export const linkGoes = (h: Hyperlink): string => (h.external ? h.target : `#${h.target}`);

/** The sheet's links in the order of their first cells. */
const linksOf = (s: SheetModel): Hyperlink[] =>
  [...s.hyperlinks].sort((a, b) => a.at.top - b.at.top || a.at.left - b.at.left);

/** A row's links, each on its first cell. */
function linkLines(o: Out, sheet: SheetModel, row: number): void {
  if (!sheet.hyperlinks.some((h) => h.at.top === row)) return;
  for (const h of linksOf(sheet).slice(0, LINKS))
    if (h.at.top === row) {
      const entry = { kind: "note", row, col: h.at.left, author: "", text: escaped(linkGoes(h)), link: true } as const;
      put(o, noteText(entry), entry, noteKey(entry));
    }
}

/** What stands for the links past those shown. */
const linksPast = (sheet: SheetModel): string[] => {
  const more = linksOf(sheet).slice(LINKS);
  const [first, last] = [more[0], more.at(-1)];
  return first === undefined || last === undefined
    ? []
    : [`# ${more.length} more cells have a link, from ${cellKey(first.at.top, first.at.left)} to ${cellKey(last.at.top, last.at.left)}: a line \`  link on ${cellKey(first.at.top, first.at.left)}: https://…\` changes one, with nothing after the colon takes it off`];
};

/** A sheet's notes and links, a line each as its file has them, by row. */
export function besideLines(sheet: SheetModel): readonly Placed[] {
  const rows = new Set([...sheet.notes.map((n) => n.at.row), ...linksOf(sheet).slice(0, LINKS).map((h) => h.at.top)]);
  const o: Out = { lines: [], entries: [] };
  for (const row of [...rows].toSorted((a, b) => a - b)) {
    noteLines(o, sheet, row);
    linkLines(o, sheet, row);
  }
  return o.entries;
}
/** A note's or a link's line. */
export const noteText = (e: Extract<SheetEntry, { kind: "note" }>): string =>
  e.link === true ? `  ${besideAt(e, cellKey(e.row, e.col))}: ${e.text}` : `  note on ${cellKey(e.row, e.col)}${byLine(e.author)}: ${e.text}`;

/** The texts of a row's cells in its block's row line, without the empty ones at its end. */
function rowCellTexts(model: WorkbookModel, sheet: SheetModel, b: Block, row: number): string[] {
  const cells: string[] = [];
  for (let col = b.left; col <= b.right; col++) {
    const c = sheet.cells.get(row, col);
    if (c === undefined || !filled(c)) cells.push("");
    else if (b.formulas.some((f) => f.col === col && f.first <= row && row <= f.last))
      cells.push(`→ ${barred(cellText(c, model).split(ARROW).slice(1).join(ARROW))}`.trimEnd());
    else cells.push(barred(textOf(c, model)));
  }
  while (cells.at(-1) === "") cells.pop();
  return cells;
}
const rowText = (row: number, cells: readonly string[]): string => `${row} |${cells.map((t) => ` ${t}`).join(" |")}`;

/** Which line of its sheet's file a cell stands on, by the line's key, and a row's line, with no other line laid out. */
export interface LinePlaces {
  keyOf(row: number, col: number): string;
  /** Null for a row in no block, whose cells have a line each, and for one that holds nothing. */
  rowLine(row: number): { readonly text: string } | null;
}

export function linePlaces(model: WorkbookModel, sheet: SheetModel): LinePlaces {
  const blocks = blocksOf(sheet, model);
  const blockAt = (row: number): Block | undefined => blocks.find((b) => b.top <= row && row <= b.bottom);
  // The runs of the rows between two blocks, or before the first or after the last.
  const runs = new Map<Block | undefined, readonly Area[]>();
  const looseRuns = (row: number): readonly Area[] => {
    const above = blocks.findLast((b) => b.bottom < row);
    const had = runs.get(above);
    if (had !== undefined) return had;
    const below = blocks.find((b) => b.top > row)?.top ?? Infinity;
    const rows = sheet.cells.rowNumbers().filter((r) => r > (above?.bottom ?? 0) && r < below);
    const found = [...runsOf(sheet, new Set(rows), rows, above).values()];
    runs.set(above, found);
    return found;
  };
  return {
    keyOf(row, col) {
      const b = blockAt(row);
      if (b !== undefined && b.left <= col && col <= b.right) return rowKey(row);
      const run = b === undefined ? looseRuns(row).find((a) => a.top <= row && row <= a.bottom && a.left <= col && col <= a.right) : undefined;
      return run === undefined ? cellKey(row, col) : a1(run);
    },
    rowLine(row) {
      const b = blockAt(row);
      const cells = b === undefined ? [] : rowCellTexts(model, sheet, b, row);
      return b === undefined || cells.length === 0 ? null : { text: rowText(row, cells) };
    },
  };
}

interface Rows {
  readonly first: number;
  readonly last: number;
}
const ALL: Rows = { first: 1, last: Infinity };
const within = (r: Rows, row: number): boolean => row >= r.first && row <= r.last;

/** A block's lines; `after` is the rows laid out between it and the next block, which its header may head too. */
function blockLines(
  o: Out,
  model: WorkbookModel,
  sheet: SheetModel,
  b: Block,
  after: readonly number[],
  asked: Rows,
): void {
  const span = a1({ top: b.top, left: b.left, bottom: b.bottom, right: b.right });
  const facts = [
    ...(b.table === null ? [] : [`table ${b.table}`]),
    ...(b.header === null ? [] : [`header row ${b.header}`]),
  ];
  put(
    o,
    `## ${span}: a row a line, its cells in columns ${columnLetters(b.left)} to ${columnLetters(b.right)}${facts.map((f) => ` · ${f}`).join("")}`,
    null,
  );
  for (const line of listsSaid(b.lists, b.bottom)) put(o, line, null);
  const formulaLines = (): void => {
    for (const { col, first, last } of b.formulas) {
      const area = { top: first, left: col, bottom: last, right: col };
      const input = sheet.cells.get(first, col)?.input;
      const formula = escaped(input?.kind === "formula" ? input.text : "");
      put(o, `${a1(area)}: ${formula}`, { kind: "range", area, formula, column: true }, a1(area));
    }
    for (const line of formLines(sheet, b, after)) put(o, line, null);
  };
  if (b.header === null) formulaLines();
  for (let row = b.top; row <= b.bottom; row++) {
    if (!within(asked, row)) {
      if (row === b.header) formulaLines();
      continue;
    }
    const cells = rowCellTexts(model, sheet, b, row);
    const notes = sheet.notes.some(
      (n) => n.at.row === row && n.at.col >= b.left && n.at.col <= b.right,
    );
    if (cells.length > 0 || notes)
      put(
        o,
        rowText(row, cells),
        { kind: "row", row, left: b.left, cells },
        rowKey(row),
      );
    noteLines(o, sheet, row);
    linkLines(o, sheet, row);
    if (row === b.header) formulaLines();
  }
}

/** A formula cell that may share a range line: its own, plainly stored. */
const groupable = (c: CellModel): boolean =>
  c.role === "own" &&
  c.formula !== null &&
  (c.formula.storage === "plain" || c.formula.storage.startsWith("shared"));

/**
 * Runs of one formula among the cells outside blocks, each along a row or down a column: down a column in which the
 * block above has a range line of its own, so the rows under one header read alike, but for a run along at least half
 * that block's row, a series of its own; else the way that takes fewer lines for the cells around that hold the
 * formula, along the row where both take as many.
 */
function runsOf(
  sheet: SheetModel,
  inRows: ReadonlySet<number>,
  rows: readonly number[],
  above: Block | undefined,
): Map<string, Area> {
  const lined = new Set(above?.formulas.map((f) => f.col));
  const half = above === undefined ? 0 : (above.right - above.left + 1) / 2;
  const runs = new Map<string, Area>();
  const taken = new Set<string>();
  const same = (a: CellModel, row: number, col: number): boolean => {
    const b = sheet.cells.get(row, col);
    return (
      b !== undefined &&
      groupable(b) &&
      b.formula?.relative === a.formula?.relative &&
      !taken.has(cellKey(row, col))
    );
  };
  for (const row of rows)
    for (const c of sheet.cells.row(row)) {
      if (!groupable(c) || taken.has(cellKey(row, c.at.col))) continue;
      let [right, bottom] = [c.at.col, row];
      while (same(c, row, right + 1)) right++;
      while (inRows.has(bottom + 1) && same(c, bottom + 1, c.at.col)) bottom++;
      if (right === c.at.col && bottom === row) continue;
      const along = right - c.at.col + 1;
      const headed = lined.has(c.at.col) && along < half;
      const down = bottom > row && (headed || bottom - row + 1 > along);
      if (down) right = c.at.col;
      else bottom = row;
      for (let r = row; r <= bottom; r++)
        for (let k = c.at.col; k <= right; k++) taken.add(cellKey(r, k));
      runs.set(cellKey(row, c.at.col), { top: row, left: c.at.col, bottom, right });
    }
  return runs;
}

function looseLines(
  o: Out,
  model: WorkbookModel,
  sheet: SheetModel,
  rows: readonly number[],
  runs: ReadonlyMap<string, Area>,
  asked: Rows,
): void {
  // A run that reaches into the rows asked for has its line where it begins.
  const begins = new Set([...runs.values()].flatMap((a) => (a.top <= asked.last && a.bottom >= asked.first ? [a.top] : [])));
  const inRun = new Set<string>();
  for (const a of runs.values())
    for (let r = a.top; r <= a.bottom; r++)
      for (let k = a.left; k <= a.right; k++) inRun.add(cellKey(r, k));
  for (const row of rows) {
    if (!within(asked, row) && !begins.has(row)) continue;
    for (const c of sheet.cells.row(row)) {
      const key = cellKey(row, c.at.col);
      const run = runs.get(key);
      if (run !== undefined) {
        const values: string[] = [];
        for (let r = run.top; r <= run.bottom; r++)
          for (let k = run.left; k <= run.right; k++) {
            const m = sheet.cells.get(r, k);
            values.push(
              m === undefined ? "" : barred(cellText(m, model).split(ARROW).slice(1).join(ARROW)),
            );
          }
        const formula = escaped(c.input.kind === "formula" ? c.input.text : "");
        put(
          o,
          `${a1(run)}: ${formula}${ARROW}${values.join(" | ")}`.trimEnd(),
          { kind: "range", area: run, formula, column: false },
          a1(run),
        );
      } else if (!inRun.has(key) && filled(c)) {
        const text = barsShown(textOf(c, model));
        const line = text.startsWith("'") ? `${key}: ${text}` : `${key}: ${text}`.trimEnd();
        put(o, line, { kind: "cell", row, col: c.at.col, text }, key);
      }
    }
    noteLines(o, sheet, row);
    linkLines(o, sheet, row);
  }
}

/** The sheet's head line: what it holds. */
function headLine(sheet: SheetModel): string {
  if (sheet.kind !== "worksheet")
    return `# ${sheet.name}: a ${sheet.kind.replace("sheet", " sheet")}, which ao shows and writes nothing on`;
  const count = eachPart(sheet.cells, "with content", [], (p) => p.rowNumbers().reduce((n, r) => n + p.row(r).filter(filled).length, 0)).reduce((a, n) => a + n, 0);
  const used = sheet.used === null ? "empty" : `${a1(sheet.used)}, ${count} cells with content`;
  return `# ${sheet.name}: ${used}`;
}

/** The rows of a sheet as its file has them, from the top: those outside blocks, and each block. */
type Stretch =
  | { readonly kind: "loose"; readonly rows: readonly number[]; readonly runs: () => ReadonlyMap<string, Area> }
  /** `after`: the rows between it and the next block, which its header may head too. */
  | { readonly kind: "block"; readonly block: Block; readonly after: readonly number[] };

function stretchesOf(sheet: SheetModel, blocks: readonly Block[]): Stretch[] {
  const rows = sheet.kind === "worksheet" ? sheet.cells.rowNumbers() : [];
  const beside = besideRows(sheet);
  const all = beside.length === 0 ? rows : [...new Set([...rows, ...beside])].toSorted((a, b) => a - b);
  const out: Stretch[] = [];
  let k = 0;
  const to = (row: number): readonly number[] => {
    const from = k;
    while (k < all.length && (all[k] ?? 0) < row) k++;
    return all.slice(from, k);
  };
  const loose = (own: readonly number[], above: Block | undefined): void => {
    if (own.length > 0) out.push({ kind: "loose", rows: own, runs: later(() => runsOf(sheet, new Set(own), own, above)) });
  };
  let above: Block | undefined;
  let between = to(blocks[0]?.top ?? Infinity);
  for (const [n, block] of blocks.entries()) {
    loose(between, above);
    to(block.bottom + 1);
    between = to(blocks[n + 1]?.top ?? Infinity);
    out.push({ kind: "block", block, after: between });
    above = block;
  }
  loose(between, above);
  return out;
}

/** The rows with a line beside a cell: a note's, or a link's. */
const besideRows = (sheet: SheetModel): number[] => [
  ...sheet.notes.map((n) => n.at.row),
  ...linksOf(sheet).slice(0, LINKS).map((h) => h.at.top),
];

/**
 * The sheet's file: its blocks, its `#` lines and its text are each made as they are first asked for. `asked`: the rows
 * whose lines the text is to have; it has what else the file says, and may have lines of other rows.
 */
export function sheetLayout(
  model: WorkbookModel,
  sheet: SheetModel,
  drawings: ReadonlyMap<string, string>,
  asked: Rows = ALL,
): SheetLayout {
  const blocks = later(() => blocksOf(sheet, model));
  const stretches = later(() => stretchesOf(sheet, blocks()));
  const facts = later(() => [headLine(sheet), ...factLines(model, sheet, drawings), ...linksPast(sheet)]);
  const written = later(() => {
    const o: Out = { lines: [...facts()], entries: [] };
    for (const s of stretches())
      if (s.kind === "loose") looseLines(o, model, sheet, s.rows, s.runs(), asked);
      else blockLines(o, model, sheet, s.block, s.after, asked);
    return { text: `${o.lines.join("\n")}\n`, entries: new Map(o.entries.map((e) => [e.key, e] as const)) };
  });
  const loose = later(() => looseLooks(sheet, stretches().flatMap((s) => (s.kind === "loose" ? s.rows : []))));
  return {
    name: sheet.name,
    get text() {
      return written().text;
    },
    get entries() {
      return written().entries;
    },
    get blocks() {
      return blocks();
    },
    get loose() {
      return loose();
    },
    get facts() {
      return facts();
    },
    merges: sheet.merges,
  };
}
