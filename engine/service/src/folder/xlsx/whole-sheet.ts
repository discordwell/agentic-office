// A sheet rebuilt with fewer rows is written whole or not at all. An agent that rebuilds a sheet writes its rows anew
// and leaves the old ones out: with one new line refused and the rest sent, the save would take the old rows out and
// what stood in for them would be nowhere. So where a save deletes or empties rows of a sheet and does not write a line
// that was to stand in for them (stands-for.ts), one refused or one its time ran out before, every change of that sheet
// waits, its looks and charts too, and the folder keeps them as written. A sheet deleted waits the same way for the
// lines of the sheets the save adds.
import { parseSheet, type Parsed, type Problem, type SheetEdit } from "../../ao/xlsx/index.ts";
import type { SheetModel } from "../../core/sml/index.ts";
import { columnLetters, parseA1 } from "@agentic-office/types";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import type { Sent } from "./send.ts";
import { standsFor, type Lost } from "./stands-for.ts";

/** What a save leaves out for a line it could not write: `edits` are not sent, and `problem` says why. */
export interface Held {
  readonly edits: ReadonlySet<SheetEdit>;
  readonly problems: readonly Problem[];
}

/** 17, 19 and 20 as "17 and 19 to 20". */
function runs(ns: ReadonlySet<number>, name: (n: number) => string): string {
  const out: [number, number][] = [];
  for (const n of [...ns].toSorted((a, b) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && last[1] + 1 === n) last[1] = n;
    else out.push([n, n]);
  }
  return out
    .map(([a, z]) => (a === z ? name(a) : `${name(a)} to ${name(z)}`))
    .join(", ")
    .replace(/, ([^,]*)$/u, " and $1");
}

/** The rows of the sheet whose every filled cell the edits empty, which are gone as much as deleted ones. */
function emptied(s: SheetModel, edits: readonly SheetEdit[]): number[] {
  const by = new Map<number, Set<number>>();
  for (const e of edits) {
    if (e.kind !== "set" || e.under !== undefined) continue;
    const p = parseA1(e.at);
    if (!p.ok) continue;
    const { top: row, left: col } = p.range;
    const cols = by.get(row) ?? new Set();
    // A cell given a value keeps its row.
    cols.add(e.value === null ? col : -1);
    by.set(row, cols);
  }
  return [...by].flatMap(([row, cols]) => {
    const filled = s.cells.row(row).filter((c) => c.input.kind !== "empty");
    return !cols.has(-1) && filled.length > 1 && filled.every((c) => cols.has(c.at.col)) ? [row] : [];
  });
}

/** What the edits take out of a sheet the file has. */
function loses(s: SheetModel, edits: readonly SheetEdit[]): Lost {
  const rows = new Set(emptied(s, edits));
  const cols = new Set<number>();
  for (const e of edits)
    if (e.kind === "delete")
      for (let n = e.first; n <= e.last; n++) (e.axis === "rows" ? rows : cols).add(n);
  return { rows, cols };
}

/** "rows 17 and 19 to 24", "column C". */
const said = ({ rows, cols }: Lost): string =>
  [
    ...(rows.size === 0 ? [] : [`${rows.size === 1 ? "row" : "rows"} ${runs(rows, String)}`]),
    ...(cols.size === 0 ? [] : [`${cols.size === 1 ? "column" : "columns"} ${runs(cols, columnLetters)}`]),
  ].join(" and ");

/** Whether an edit puts cells in: one that empties a cell and is refused loses nothing. */
const isContent = (e: SheetEdit): boolean =>
  e.kind === "fill" || e.kind === "insert" || (e.kind === "set" && e.value !== null);

/** The lines of cells or rows of each file the save did not write: those of `edits`, and those it could not read. */
function notWritten(
  problems: readonly Problem[],
  edits: readonly SheetEdit[],
  wrote: (path: string) => string | null,
): Map<string, Parsed[]> {
  const at = new Map<string, Set<number>>();
  const add = (file: string, lines: readonly number[]): void =>
    void at.set(file, new Set([...(at.get(file) ?? []), ...lines]));
  for (const e of edits) if (isContent(e)) add(e.from.file, e.from.lines);
  for (const p of problems) if (p.line !== null && p.anew !== true) add(p.file, [p.line, ...(p.also ?? [])]);
  const out = new Map<string, Parsed[]>();
  for (const [file, lines] of at) {
    if (!file.startsWith("sheets/")) continue;
    const mine = parseSheet(wrote(file) ?? "").filter(
      (p) => lines.has(p.line) && p.kind !== "fact" && p.kind !== "note" && p.kind !== "blank",
    );
    if (mine.length > 0) out.set(file, mine);
  }
  return out;
}

/** What a turn did not write: the lines no edit was read from, those the core refused, those the limit cut. */
export interface Unwritten {
  readonly problems: readonly Problem[];
  readonly refused: Sent["refused"];
  readonly cut: readonly SheetEdit[];
}

const WAITS =
  "nothing of the sheet is written, and your lines for it are kept, those in format.md and charts.md too";

/**
 * What of `edits` waits, as the turn did not write each line of what is to stand in for what it takes out. A sheet that
 * waits writes none of its lines, so a row of another sheet moved to one of them waits too.
 */
export function heldBack(
  now: WorkbookLayout,
  wrote: (path: string) => string | null,
  edits: readonly SheetEdit[],
  { problems, refused, cut }: Unwritten,
): Held {
  const late = new Set(cut);
  const held = new Set<SheetEdit>();
  const why: Problem[] = [];
  let sheets = now.model.sheets;
  for (let more = true; more; ) {
    const failed = notWritten(problems, [...refused.map((r) => r.edit), ...held], wrote);
    const short = notWritten(problems, [...refused.map((r) => r.edit), ...held, ...cut], wrote);
    const waits = sheets.filter((s) => {
      const [file, mine] = [sheetPath(s.name), edits.filter((e) => ofSheet(e, s.name))];
      const lacks = (lost: Lost, lines: ReadonlyMap<string, Parsed[]>): boolean => {
        if (lost.rows.size + lost.cols.size === 0 || lines.size === 0) return false;
        const base = now.sheets.get(file);
        return base !== undefined && standsFor(base, wrote(file) ?? "", lost, lines.get(file) ?? [], [...lines.values()].flat());
      };
      const lost = loses(s, mine);
      const refusal = lacks(lost, failed);
      // A line cut stands in only for what the turn took out: a delete cut with it takes out nothing.
      if (!refusal && !lacks(loses(s, mine.filter((e) => !late.has(e))), short)) return false;
      for (const e of mine) held.add(e);
      why.push({
        file,
        line: null,
        text: "the whole sheet",
        why: `it waits, since the save takes out its ${said(lost)} and ${refusal ? "could not write" : "its time ran out before"} every line that stands in for what goes: ${WAITS}: ${refusal ? "fix the ones named here and save again" : "save again"}`,
        waits: true,
      });
      return true;
    });
    sheets = sheets.filter((s) => !waits.includes(s));
    more = waits.length > 0;
  }
  const short = notWritten(problems, [...refused.map((r) => r.edit), ...cut], wrote);
  const added = edits
    .flatMap((e) => (e.kind === "tab" && e.item.add !== undefined ? [e.item.add] : []))
    .filter((name) => short.has(sheetPath(name)));
  for (const e of added.length === 0 ? [] : edits) {
    if (e.kind !== "tab" || e.item.delete === undefined || late.has(e)) continue;
    held.add(e);
    why.push({
      file: "book.md",
      line: null,
      text: e.item.delete,
      why: `the sheet is not deleted, as the save could not write every line of ${added.join(" and ")}, which it adds: once those lines are written, remove its line again`,
    });
  }
  return { edits: held, problems: why };
}

/** Whether an edit waits with its sheet: its tab, its panes and its printing do not. */
const ofSheet = (e: SheetEdit, name: string): boolean => e.kind !== "tab" && e.kind !== "view" && e.sheet === name;
