// Two lines of a sheet file that write one cell: the later line's value is the cell's, as `B4:B5: 2` and then `B5: 1`
// leave B5 1, and the receipt says which line's value it took. A new line's cell is told apart from the cell laid out
// at its address. Two lines of one key are read before this (diff.ts: only the first is read). A range line's formula
// and a cell line's value for one cell go the same way: `C2:C6: =B2*3` and then `C4: =B4*5` fill C2:C3 and C5:C6,
// whether or not the C4 line changed since the folder was laid out, so the same lines saved twice write nothing. Words
// that a later line puts over a value or a formula, or a range's over the contents of single cells, are no later value,
// but a look or a remark typed in the wrong place: the first line's stands and the later one is named, not written.
import { parseA1, type Area, type ValueInput } from "@agentic-office/types";
import { renderNumber } from "../../core/sml/index.ts";
import { keepEdits, movedTo, type Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";
import { newKey } from "./new-lines.ts";
import type { Parsed } from "./parse.ts";
import { cellKey } from "./sheet.ts";
import { writtenPart } from "./text.ts";

type Write = Extract<SheetEdit, { kind: "set" }>;
type Fill = Extract<SheetEdit, { kind: "fill" }>;

const keyOf = (e: Write): string => (e.under === undefined ? e.at : newKey(e.under, e.at));

/** A cell as the receipt names it: a new line's with its line's kind. */
const nameOf = (e: Write): string =>
  e.under === undefined ? e.at : `${e.at} (new ${e.under.axis === "cols" ? "column" : "row"})`;

/** A value as a line gives it: a number typed in a form, a time or an amount of money, in that form. */
function shown(v: ValueInput): string {
  if (v === null) return "empty";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v !== "object") return String(v);
  if ("text" in v) return v.text;
  if ("date" in v) return v.date;
  const r = renderNumber({ kind: "number", n: v.number }, v.format ?? "General", false);
  return "shown" in r ? r.shown : String(v.number);
}

/** Cells named one by one in a note; past this many the rest are counted. */
const NAMED = 8;

/** The cells of a one-row or one-column area, in order; none for a block, which a fill edit never is. */
function cellsOf(a: Area): string[] {
  if (a.top !== a.bottom && a.left !== a.right) return [];
  const out: string[] = [];
  for (let row = a.top; row <= a.bottom; row++)
    for (let col = a.left; col <= a.right; col++) out.push(cellKey(row, col));
  return out;
}

/** A fill's cells but `taken`, in runs, each with the formula moved to its first cell. */
function around(f: Fill, area: Area, taken: ReadonlySet<string>): Fill[] {
  const runs: string[][] = [];
  let open = false;
  for (const at of cellsOf(area)) {
    if (taken.has(at)) open = false;
    else if (open) runs.at(-1)?.push(at);
    else {
      runs.push([at]);
      open = true;
    }
  }
  return runs.map((run) => {
    const range = run.length === 1 ? (run[0] ?? "") : `${run[0] ?? ""}:${run.at(-1) ?? ""}`;
    return { ...f, range, formula: movedTo(f.formula, area, run[0] ?? "") };
  });
}

const lineOf = (e: SheetEdit): number => e.from.lines[0] ?? 0;

/**
 * The cells of fill `f` over `area` that lines after its own take: each cell a later set writes, and each a later cell
 * line names that writes nothing, as the file holds what it says already. The receipt says which line each cell took.
 */
function takenFrom(c: Ctx, f: Fill, area: Area, later: readonly Write[]): string[] {
  const written = new Set(later.map((e) => e.at));
  const held = cellsOf(area).filter((at) => (c.named.get(at)?.line ?? 0) > lineOf(f) && !written.has(at));
  for (const e of later) {
    const was = `written over line ${lineOf(f)}'s ${movedTo(f.formula, area, e.at)}`;
    c.notes.push(`${c.path}: ${e.at} takes line ${lineOf(e)}'s ${shown(e.value)}, ${was}`);
  }
  for (const at of held) {
    const own = c.named.get(at);
    const not = `not line ${lineOf(f)}'s ${movedTo(f.formula, area, at)}`;
    c.notes.push(`${c.path}: ${at} keeps line ${own?.line ?? 0}'s ${writtenPart(own?.text ?? "").trim()}, ${not}`);
  }
  return [...written, ...held];
}

/**
 * A fill over cells later lines take leaves them to those lines, its other cells in runs; a set of an earlier line on
 * a cell a fill covers is dropped. The receipt says which line each cell took.
 */
function fillsAround(c: Ctx): void {
  const sets = c.edits.filter((e): e is Write => e.kind === "set" && e.under === undefined);
  const gone = new Set<SheetEdit>();
  const parts = new Map<SheetEdit, Fill[]>();
  for (const f of c.edits) {
    const p = f.kind === "fill" ? parseA1(f.range) : null;
    if (f.kind !== "fill" || p?.ok !== true) continue;
    const cells = new Set(cellsOf(p.range));
    const met = sets.filter((e) => cells.has(e.at));
    for (const e of met.filter((x) => lineOf(x) < lineOf(f))) {
      gone.add(e);
      const was = `written over line ${lineOf(e)}'s ${shown(e.value)}`;
      c.notes.push(`${c.path}: ${e.at} takes line ${lineOf(f)}'s ${movedTo(f.formula, p.range, e.at)}, ${was}`);
    }
    const taken = takenFrom(c, f, p.range, met.filter((e) => lineOf(e) > lineOf(f)));
    if (taken.length > 0) parts.set(f, around(f, p.range, new Set(taken)));
  }
  const kept = c.edits.flatMap((e) => (gone.has(e) ? [] : (parts.get(e) ?? [e])));
  keepEdits(c, kept);
}

const isFormula = (v: ValueInput): boolean => typeof v === "string" && v.startsWith("=");
const isWords = (v: ValueInput): boolean => (typeof v === "string" && !isFormula(v)) || (typeof v === "object" && v !== null && "text" in v);

/** What an earlier line gives a cell; `value`: it is no words. */
interface Given {
  readonly line: number;
  readonly at: string;
  readonly said: string;
  readonly value: boolean;
}

/** Takes out the words of a line over what an earlier line of no more cells gives, and names the line. */
function wordsOver(c: Ctx, parsed: readonly Parsed[], lines: readonly string[]): void {
  const areas = new Map(parsed.flatMap((p) => (p.kind === "range" ? [[p.line, p.area] as const] : [])));
  const sizeOf = (line: number): number => {
    const a = areas.get(line);
    return a === undefined ? 1 : (a.bottom - a.top + 1) * (a.right - a.left + 1);
  };
  const [given, over] = [new Map<string, Given>(), new Map<number, Given>()];
  const lost = new Set<SheetEdit>();
  const met = Map.groupBy(c.edits.flatMap((e) => (e.kind === "set" ? [e] : [])), lineOf);
  const give = (key: string, g: Given): void => void (given.has(key) || given.set(key, g));
  /** Words over a value, or a range's over anything of a line of fewer cells; a line of more cells is written to be filled in. */
  const misplaced = (g: Given, e: Write): boolean => {
    const [was, now] = [sizeOf(g.line), sizeOf(lineOf(e))];
    return isWords(e.value) && g.line < lineOf(e) && (g.value ? was <= now : was < now);
  };
  for (const e of c.edits) {
    const p = e.kind === "fill" ? parseA1(e.range) : null;
    if (e.kind === "fill" && p?.ok === true) for (const at of cellsOf(p.range)) give(at, { line: lineOf(e), at, said: movedTo(e.formula, p.range, at), value: true });
    if (e.kind !== "set") continue;
    const first = given.get(keyOf(e));
    if (first === undefined && e.value !== null) give(keyOf(e), { line: lineOf(e), at: e.at, said: shown(e.value), value: !isWords(e.value) });
    else if (first !== undefined && misplaced(first, e) && !over.has(lineOf(e))) over.set(lineOf(e), first);
  }
  for (const [line, first] of over) {
    for (const e of met.get(line) ?? []) if ((given.get(keyOf(e))?.line ?? line) < line) lost.add(e);
    const why = `line ${first.line} gives ${first.at} ${first.said}, and this line's words would go over it: write a cell once, and a look under ## ${c.sheet} in format.md`;
    c.problems.push({ file: c.path, line, text: (lines[line - 1] ?? "").trim(), why });
  }
  if (lost.size > 0) keepEdits(c, c.edits.filter((e) => !lost.has(e)));
}

/**
 * Each cell's set edits but the last line's, dropped, with a note for each two lines of the cells the later takes:
 * the values of one cell, or the cells of many. Then fills and sets of one cell, the later line's taken.
 */
export function laterLines(c: Ctx, parsed: readonly Parsed[], lines: readonly string[]): void {
  wordsOver(c, parsed, lines);
  const sets = c.edits.flatMap((e, k) => (e.kind === "set" ? [[k, e] as const] : []));
  const last = new Map(sets.map(([k, e]) => [keyOf(e), e] as const));
  const gone = new Set<number>();
  const pairs = new Map<string, [Write, Write][]>();
  for (const [k, e] of sets) {
    const later = last.get(keyOf(e));
    if (later === undefined || later === e) continue;
    gone.add(k);
    const pair = `${e.from.lines[0] ?? 0} ${later.from.lines[0] ?? 0}`;
    pairs.set(pair, [...(pairs.get(pair) ?? []), [e, later]]);
  }
  for (const [pair, cells] of pairs) {
    const [mine, theirs] = pair.split(" ");
    const [one] = cells;
    if (cells.length === 1 && one !== undefined) {
      const [now, was] = [shown(one[1].value), shown(one[0].value)];
      const over = `written over line ${mine}'s ${was}`;
      c.notes.push(`${c.path}: ${nameOf(one[0])} takes line ${theirs}'s ${now}, ${over}`);
      continue;
    }
    const named = cells.slice(0, NAMED).map(([e]) => nameOf(e));
    const more = cells.length > NAMED ? ` and ${cells.length - NAMED} more` : "";
    const over = `written over line ${mine}'s`;
    c.notes.push(`${c.path}: ${named.join(", ")}${more} take line ${theirs}'s values, ${over}`);
  }
  const kept = c.edits.filter((_, k) => !gone.has(k));
  keepEdits(c, kept);
  fillsAround(c);
}
