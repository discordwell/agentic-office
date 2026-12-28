// The agent's lines of new rows and columns that a save did not write, as the folder laid out anew keeps them, each in
// its new numbers, so the next save takes it again once fixed: an insert line, with the lines under it, at the file's
// end; a `+ |` line under the row it goes below, with its notes; and a cell of a `+ |` line whose row went in, as a line
// for that cell. One whose number could name another row there, or whose formula reads a row that is not in the file,
// is not kept, and the receipt quotes it.
import {
  addressed,
  anchored,
  insertAt,
  keptAt,
  keyed,
  mapped,
  newCellAt,
  newRowAt,
  newRowsNote,
  noteKey,
  rowKey,
  type NewLines,
  type Parsed,
  type Place,
  type Problem,
  type SheetEdit,
  type SheetLayout,
} from "@agentic-office/service/ao/xlsx";
import type { Sent } from "@agentic-office/service/folder/xlsx";

type Insert = Extract<SheetEdit, { kind: "insert" }>;
type NewRow = Extract<Parsed, { kind: "new_row" }>;
type Note = Extract<Parsed, { kind: "note" }>;

/** A sheet's file as the agent wrote it, and what the save made of it. */
export interface Wrote {
  readonly path: string;
  readonly sheet: string;
  readonly lines: readonly string[];
  readonly parsed: readonly Parsed[];
  readonly fills: NewLines["fills"];
  /** The lines the save did not write. */
  readonly keep: ReadonlySet<number>;
  /** The inserts and deletes it made on the sheet. */
  readonly made: readonly SheetEdit[];
  readonly problems: readonly Problem[];
  readonly refused: Sent["refused"];
  /** The sheet as it was laid out, and as the save left it. */
  readonly was: SheetLayout;
  readonly laid: SheetLayout;
}

export interface NewKept {
  /** The lines that go under a row's line, by its row. */
  readonly under: ReadonlyMap<number, readonly string[]>;
  readonly end: readonly string[];
  /** The lines for a cell of a row that went in, by the cell. */
  readonly cells: ReadonlyMap<string, string>;
  /** The lines of the agent's file that these hold. */
  readonly kept: ReadonlySet<number>;
  /** The notes under `+ |` lines, which are those rows' and no row's that the folder shows at their number. */
  readonly notes: ReadonlySet<number>;
}

const textOf = (w: Wrote, p: Parsed): string => w.lines[p.line - 1] ?? "";

const INSERT = /^\s*insert\b/iu;

/** Each insert line the save did not make with the lines under it that it holds, as the file laid out anew has them. */
function insertsKept(w: Wrote, kept: Set<number>): string[] {
  return w.parsed.flatMap((p, k) => {
    if (!w.keep.has(p.line)) return [];
    const out: string[] = [];
    const take = (line: number, text: string | null): void => {
      if (text === null) return;
      out.push(text);
      kept.add(line);
    };
    if (p.kind === "unknown" && INSERT.test(p.text) && w.made.length === 0) {
      take(p.line, textOf(w, p));
      for (const x of w.problems)
        if (x.file === w.path && x.under === p.line && x.line !== null) take(x.line, w.lines[x.line - 1] ?? "");
    }
    if (p.kind !== "structure" || p.op.verb !== "insert") return out;
    take(p.line, insertAt(textOf(w, p), p.op, w.made, w.sheet));
    if (out.length === 0) return out;
    for (const q of w.parsed.slice(k + 1)) {
      if (q.kind === "blank") continue;
      const fill = w.fills.get(q.line);
      if (!keyed(q) || fill === undefined) break;
      take(q.line, keptAt(textOf(w, q), q, fill, w.made, w.sheet));
    }
    return out;
  });
}

/** A run of `+ |` lines, as the save reads it: the row line above it, and its lines, each with the notes under it. */
interface Run {
  readonly after: number;
  readonly rows: { readonly p: NewRow; readonly notes: Note[] }[];
}

function runsOf(w: Wrote): Run[] {
  const out: Run[] = [];
  let [last, run]: [number | null, Run | null] = [null, null];
  for (const p of w.parsed) {
    if (p.kind === "new_row" && last !== null) {
      if (run === null) out.push((run = { after: last, rows: [] }));
      run.rows.push({ p, notes: [] });
    } else if (p.kind === "note" && run !== null) {
      if (newRowsNote(p.row, last, run.rows.length, w.was)) run.rows.at(-1)?.notes.push(p);
    } else run = null;
    if (p.kind === "row" && !w.fills.has(p.line)) last = Math.max(last ?? 0, p.row);
  }
  return out;
}

/** The place, among the rows the save made of a run, of each of its lines that made one. */
function madeOf(w: Wrote, run: Run): Map<number, number> {
  const own = new Set(run.rows.map((r) => r.p.line));
  const e = w.made.find((x): x is Insert => x.kind === "insert" && x.from.file === w.path && own.has(x.from.lines[0] ?? 0));
  return new Map(run.rows.flatMap((r, j) => {
    const k = e?.from.lines.indexOf(r.p.line) ?? -1;
    return k < 0 ? [] : [[j, k + 1] as const];
  }));
}

/** Where the file laid out anew has the rows a run's lines name, where it keeps the lines `held` below row `at`. */
function placeIn(w: Wrote, run: Run, made: ReadonlyMap<number, number>, at: number, held: readonly number[]): Place {
  const top = anchored(run.after, "rows", w.made);
  return (n, axis) => {
    if (axis === "cols") return mapped(n, axis, w.made);
    const j = n - run.after - 1;
    if (held.includes(j)) return at + held.indexOf(j) + 1;
    const own = j >= 0 && j < run.rows.length;
    const k = made.get(j);
    const to = own ? (k === undefined ? null : top + k) : mapped(n, axis, w.made);
    return to !== null && to > at && to <= at + held.length ? null : to;
  };
}

/** A run's lines the save made no row of, under the row each goes below, and its cells that a row went in without. */
function runKept(w: Wrote, run: Run, kept: Set<number>, under: Map<number, string[]>, cells: Map<string, string>): void {
  const made = madeOf(w, run);
  const wide = w.made.some((e) => (e.kind === "insert" || e.kind === "delete") && e.axis === "cols");
  const top = anchored(run.after, "rows", w.made);
  const groups = Map.groupBy(
    run.rows.flatMap((r, j) => (made.has(j) || !w.keep.has(r.p.line) ? [] : [j])),
    (j) => top + [...made].filter(([x]) => x < j).length,
  );
  for (const [at, held] of wide ? [] : groups) {
    const place = placeIn(w, run, made, at, held);
    const lines = held.map((j) => {
      const { p, notes } = run.rows[j] as Run["rows"][number];
      const text = newRowAt(textOf(w, p), w.sheet, place);
      return [[p.line, text] as const, ...notes.map((n) => [n.line, addressed(textOf(w, n), n, place)] as const)];
    });
    if (w.laid.entries.get(rowKey(at))?.kind !== "row" || lines.some(([row]) => row?.[1] == null)) continue;
    for (const [line, text] of lines.flat()) {
      if (text === null) continue;
      under.set(at, [...(under.get(at) ?? []), text]);
      kept.add(line);
    }
  }
  const place = placeIn(w, run, made, 0, []);
  for (const { line, at, text } of cellsLeft(w)) {
    const j = run.rows.findIndex((r) => r.p.line === line);
    const [col, row] = [/^[A-Z]+/u.exec(at)?.[0] ?? "", place(Number(/\d+$/u.exec(at)?.[0] ?? 0), "rows")];
    const said = made.has(j) && !wide && row !== null ? newCellAt(text, w.sheet, place) : null;
    if (said === null) continue;
    cells.set(`${col}${row}`, `${col}${row}: ${said}`);
    kept.add(line);
  }
}

/** The cells of `+ |` lines the save did not write, each at its address in the run's numbers, with its text. */
function cellsLeft(w: Wrote): { readonly line: number; readonly at: string; readonly text: string }[] {
  const rows = new Set(w.parsed.flatMap((p) => (p.kind === "new_row" ? [p.line] : [])));
  const read = w.problems.flatMap((x) => {
    const m = /^([A-Z]{1,3}\d+): (.*)$/su.exec(x.text);
    return x.file === w.path && x.line !== null && x.anew !== true && m !== null
      ? [{ line: x.line, at: m[1] ?? "", text: m[2] ?? "" }]
      : [];
  });
  const sent = w.refused.flatMap(({ edit: e }) =>
    e.kind === "set" && e.under !== undefined && e.from.file === w.path
      ? [{ line: e.from.lines[0] ?? 0, at: e.at, text: e.from.after }]
      : [],
  );
  return [...read, ...sent].filter((x) => rows.has(x.line));
}

export function newKept(w: Wrote): NewKept {
  const [kept, under, cells] = [new Set<number>(), new Map<number, string[]>(), new Map<string, string>()];
  const end = insertsKept(w, kept);
  const runs = runsOf(w);
  for (const run of runs) runKept(w, run, kept, under, cells);
  const notes = new Set(runs.flatMap((r) => r.rows.flatMap((x) => x.notes.map((n) => n.line))));
  return { under, end, cells, kept, notes };
}
