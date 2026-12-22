// The agent's lines a save's new layout keeps: a cell, range, row or note line that the save did not write, of an old
// sheet or of one the save made, goes back in place of the fresh line with its key, its address moved to where the
// save's inserts and deletes left its cell (kept-at.ts), so the next save takes it again once fixed, for that cell. A
// line of no key (a new row, an insert) is not kept: the receipt quotes it, to write again. A sheet whose every line
// waits (whole-sheet.ts) keeps its file as written, and its lines of format.md and charts.md. A kept row line is cut
// again to its block's columns as the save left them: a block that took in a cell written beside it is wider, and the
// old line's missing cell would read as emptied.
import {
  blockOf,
  keptAt,
  keyed,
  newLine,
  newLinesOf,
  noteKey,
  nowNamed,
  parseSheet,
  rowKey,
  stillLine,
  type Parsed,
  type Problem,
  type SheetEdit,
  type SheetLayout,
} from "@agentic-office/service/ao/xlsx";
import type { Paths } from "@agentic-office/host/state";
import { nowText } from "./folder.ts";
import { keptCharts } from "./kept-charts.ts";
import { keptLooks } from "./kept-looks.ts";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import type { Sent } from "./send.ts";

export const keyOf = (p: Parsed): string | null =>
  p.kind === "cell" || p.kind === "range"
    ? p.key
    : p.kind === "row"
      ? rowKey(p.row)
      : p.kind === "note"
        ? noteKey(p.row, p.col)
        : null;

/**
 * Files kept whole: every changed one when the save wrote nothing and refused something (laying the folder out again
 * would drop a new sheet's file); else a new sheet's file whose sheet was not made, and book.md when none of its lines
 * was written. A save whose every line asked for what the file holds keeps nothing: the folder is laid out again, and
 * nothing is left to fix. The file of a sheet the save deleted is no new sheet's: the folder has no file for it.
 */
function keptWhole(
  p: Paths,
  before: WorkbookLayout,
  after: WorkbookLayout,
  changed: readonly string[],
  problems: readonly Problem[],
  sent: Sent,
): Map<string, string> {
  const wrote = sent.applied.flatMap((a) => a.edits);
  const bookFailed =
    !wrote.some((e) => e.from.file === "book.md") &&
    [...problems.map((x) => x.file), ...sent.refused.map((r) => r.edit.from.file)].includes(
      "book.md",
    );
  const failed = problems.length + sent.refused.length > 0;
  const out = new Map<string, string>();
  for (const path of changed) {
    const text = nowText(p, path);
    if (text === null) continue;
    const orphan = path.startsWith("sheets/") && !after.files.has(path) && !before.files.has(path);
    if ((wrote.length === 0 && failed) || orphan || (path === "book.md" && bookFailed))
      out.set(path, text);
  }
  return out;
}

export function keptLines(
  p: Paths,
  before: WorkbookLayout,
  after: WorkbookLayout,
  changed: readonly string[],
  problems: readonly Problem[],
  sent: Sent,
): Map<string, string> {
  const whole = keptWhole(p, before, after, changed, problems, sent);
  if (sent.applied.length === 0) return whole;
  const lines = new Map<string, Set<number>>();
  const note = (file: string, line: number | null): void => {
    if (line !== null) lines.set(file, new Set([...(lines.get(file) ?? []), line]));
  };
  // A line that names a cell of the lines an insert adds holds no address the new layout keeps: the receipt quotes it.
  // A line the agent removed is in the file no more: the number its edit names is the layout's, not the file's.
  for (const x of problems) if (x.anew !== true) for (const l of [x.line, ...(x.also ?? [])]) note(x.file, l);
  for (const r of sent.refused)
    if (!newLine(r.edit) && r.edit.from.gone !== true)
      for (const l of r.edit.from.lines) note(r.edit.from.file, l);
  const out = whole;
  const named = nowNamed(before.model, after.model);
  const sheets = sheetFilesNow(before, after);
  const waits = problems.flatMap((x) => (x.waits === true ? [sheets(x.file).path] : []));
  for (const path of changed) {
    const held = sheets(path).path;
    const text = waits.includes(held) ? nowText(p, path) : null;
    if (text !== null) out.set(held, text);
  }
  const charts = lines.get("charts.md");
  const [fresh, now] = [after.files.get("charts.md")?.text, nowText(p, "charts.md")];
  if (!out.has("charts.md") && charts !== undefined && fresh !== undefined && now !== null)
    out.set("charts.md", keptCharts(fresh, now, charts, named));
  const looks = lines.get("format.md");
  const [laidLooks, nowLooks] = [after.files.get("format.md")?.text, nowText(p, "format.md")];
  if (!out.has("format.md") && looks !== undefined && laidLooks !== undefined && nowLooks !== null) {
    const unmoved = (s: string): string | null => (moves(sent, s).length > 0 ? null : named(s));
    const text = keptLooks(laidLooks, nowLooks, looks, unmoved);
    if (text !== laidLooks) out.set("format.md", text);
  }
  for (const path of changed) {
    const held = sheets(path);
    if (out.has(held.path)) continue;
    const keep = lines.get(path);
    const fresh = after.files.get(held.path)?.text;
    const now = nowText(p, path);
    const laid = after.sheets.get(held.path);
    if (keep === undefined || fresh === undefined || now === null || laid === undefined) continue;
    // A sheet the save made has no layout before it: its lines name its cells as the save laid them out.
    const was = held.was ?? laid;
    const agent = agentLines(now, keep, was, moves(sent, was.name), path);
    if (agent.size > 0) out.set(held.path, placedLines(fresh, agent, was, laid));
  }
  const names = [...before.sheets].flatMap(([path, s]) => (waits.includes(sheets(path).path) ? [s.name] : []));
  for (const path of names.length === 0 ? [] : ["format.md", "charts.md"]) {
    const [laid, now] = [out.get(path) ?? after.files.get(path)?.text, nowText(p, path)];
    if (changed.includes(path) && laid !== undefined && now !== null) out.set(path, keptSections(laid, now, names, named));
  }
  return out;
}

/**
 * A file laid out anew with the agent's lines under the headings of `sheets` in place of the fresh ones; `named` gives
 * each sheet's name now, by which the agent may have headed its lines too.
 */
function keptSections(
  laid: string,
  now: string,
  sheets: readonly string[],
  named: (sheet: string) => string,
): string {
  const out = laid.replace(/\n$/u, "").split("\n");
  const mine = now.replace(/\n$/u, "").split("\n");
  const under = (lines: readonly string[], sheet: string): readonly [number, number] => {
    const head = lines.indexOf(`## ${sheet}`);
    if (head < 0) return [lines.length, lines.length];
    const next = lines.findIndex((l, k) => k > head && l.startsWith("## "));
    return [head, next < 0 ? lines.length : next];
  };
  for (const s of sheets) {
    const [from, to] = under(out, named(s));
    const [head, ...lines] = mine.slice(...under(mine, mine.includes(`## ${s}`) ? s : named(s)));
    out.splice(from, to - from, ...(head === undefined ? [] : [`## ${named(s)}`, ...lines]));
  }
  return `${out.join("\n")}\n`;
}

/**
 * Where the folder holds a sheet's file now, and the sheet's layout before the save, by the path the agent wrote it at:
 * a sheet the save renamed has its file under its new name, and the agent may have written its lines there or under
 * the old one.
 */
function sheetFilesNow(
  before: WorkbookLayout,
  after: WorkbookLayout,
): (path: string) => { readonly path: string; readonly was: SheetLayout | undefined } {
  const named = nowNamed(before.model, after.model);
  const now = [...before.sheets].map(([path, was]) => ({ old: path, path: sheetPath(named(was.name)), was }));
  return (path) => now.find((s) => s.old === path) ?? now.find((s) => s.path === path) ?? { path, was: undefined };
}

/** The inserts and deletes the save made on a sheet. */
const moves = (sent: Sent, sheet: string): SheetEdit[] =>
  sent.applied.flatMap((a) =>
    a.edits.filter((e) => (e.kind === "insert" || e.kind === "delete") && e.sheet === sheet),
  );

/**
 * The agent's lines to keep, by the key each has in the new layout: a line moved to where the save's inserts and
 * deletes left the cell it names, so it never names another cell there; a line whose cell a delete took is not kept,
 * nor one that fills a line of an insert the save did not make, whose number is another line's.
 */
function agentLines(
  now: string,
  keep: ReadonlySet<number>,
  was: SheetLayout,
  made: readonly SheetEdit[],
  path: string,
): Map<string, string> {
  const lines = now.replace(/\n$/u, "").split("\n");
  const parsed = parseSheet(now);
  const { fills } = newLinesOf(parsed, was, lines);
  const agent = new Map<string, string>();
  let insert = 0;
  for (const x of parsed) {
    // The lines that fill an insert's lines stand right under it.
    if (x.kind === "structure") insert = x.line;
    if (!keep.has(x.line) || !keyed(x)) continue;
    if (fills.has(x.line) && !made.some((e) => e.from.file === path && e.from.lines.includes(insert))) continue;
    const text = lines[x.line - 1] ?? "";
    const there = made.length === 0 ? text : keptAt(text, x, fills.get(x.line), made, was.name);
    const q = there === null ? undefined : parseSheet(there)[0];
    const key = q === undefined ? null : keyOf(q);
    if (key !== null && there !== null) agent.set(key, there);
  }
  return agent;
}

/** The row a line is about, for placing a kept line by row: a cell's, a range's first, a block heading's first. */
function rowOf(p: Parsed, text: string): number | null {
  if (p.kind === "cell" || p.kind === "row" || p.kind === "note") return p.row;
  if (p.kind === "range") return p.area.top;
  const heading = /^## [A-Z]+(\d+)/u.exec(text);
  return heading === null ? null : Number(heading[1]);
}

/**
 * The fresh layout with the agent's kept lines in place of the lines of their keys; a kept line whose key the
 * layout no longer holds, as a cell that a block took in, goes after the last line of its row or above, so the next
 * save takes it again.
 */
function placedLines(
  fresh: string,
  agent: ReadonlyMap<string, string>,
  was: SheetLayout,
  now: SheetLayout,
): string {
  const freshLines = fresh.replace(/\n$/u, "").split("\n");
  const parsed = parseSheet(fresh);
  const keys = new Set(parsed.map((x) => keyOf(x) ?? ""));
  const orphans = [...agent]
    .filter(([key]) => !keys.has(key))
    .map(([, text]) => {
      const p = parseSheet(text)[0];
      return { text, row: p === undefined ? null : rowOf(p, text) };
    })
    .toSorted((a, b) => (a.row ?? Infinity) - (b.row ?? Infinity));
  const out: string[] = [];
  for (const x of parsed) {
    const line = freshLines[x.line - 1] ?? "";
    const row = rowOf(x, line);
    while (row !== null && (orphans[0]?.row ?? Infinity) < row)
      out.push(orphans.shift()?.text ?? "");
    const mine = agent.get(keyOf(x) ?? "");
    out.push(mine === undefined ? line : x.kind === "row" ? recut(mine, x.row, was, now) : mine);
    // A kept cell or range line stands over values of the formula the file still holds there: it says so.
    const still = mine === undefined || mine === line || x.kind === "row" ? null : stillLine(line);
    if (still !== null) out.push(still);
  }
  out.push(...orphans.map((o) => o.text));
  return `${out.join("\n")}\n`;
}

/** A block's columns at a layout for a row: its first and last; null when no block holds the row. */
function span(l: SheetLayout, row: number): { left: number; right: number } | null {
  const b = blockOf(l.blocks, row);
  return b === undefined ? null : { left: b.left, right: b.right };
}

/**
 * The agent's row line cut to the row's block as the save left it: the cells of the columns its old block held are
 * the agent's, every other cell is the fresh layout's. Unchanged when the block kept its columns, or when the agent's
 * line holds a cell left of the new block, which a row line there cannot say.
 */
function recut(mine: string, row: number, was: SheetLayout, now: SheetLayout): string {
  const [old, fresh] = [span(was, row), span(now, row)];
  const p = parseSheet(mine)[0];
  const entry = now.entries.get(rowKey(row));
  if (old === null || fresh === null || p?.kind !== "row" || entry?.kind !== "row") return mine;
  if (old.left === fresh.left && old.right === fresh.right) return mine;
  const last = Math.max(old.right, old.left + p.cells.length - 1);
  const lost = p.cells.slice(0, Math.max(0, fresh.left - old.left)).some((t) => t !== "");
  if (lost) return mine;
  const cells: string[] = [];
  for (let col = fresh.left; col <= Math.max(fresh.right, last); col++)
    cells.push(
      col >= old.left && col <= last
        ? (p.cells[col - old.left] ?? "")
        : (entry.cells[col - entry.left] ?? ""),
    );
  while (cells.at(-1) === "") cells.pop();
  return `${row} |${cells.map((t) => ` ${t}`).join(" |")}`;
}
