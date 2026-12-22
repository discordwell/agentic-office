// The agent's lines a save's new layout keeps: a cell, range, row or note line that the save did not write, of an old
// sheet or of one the save made, goes back in place of the fresh line with its key, its address moved to where the
// save's inserts and deletes left its cell (kept-at.ts), so the next save takes it again once fixed, for that cell; so
// does a line of a new row or column, or an insert line (kept-new.ts). The receipt quotes the few that no number of the
// new layout names, to write again. A sheet whose every line
// waits (whole-sheet.ts) keeps its file as written, and its lines of format.md and charts.md. A kept row line is cut
// again to its block's columns as the save left them: a block that took in a cell written beside it is wider, and the
// old line's missing cell would read as emptied. One whose table the folder shows a cell a line stands under the heading
// it was written under, which its cells' columns are read from. What a kept line shows is what its cells come to after
// the save (kept-shown.ts).
import {
  blockOf,
  cellKey,
  headedRows,
  headingLine,
  keptAt,
  keyed,
  leftsOf,
  listsBeside,
  mapped,
  newLine,
  newLinesOf,
  noteKey,
  nowNamed,
  origin,
  parseSheet,
  rowKey,
  stillLine,
  type Headed,
  type Parsed,
  type Problem,
  type SheetEdit,
  type SheetLayout,
} from "@agentic-office/service/ao/xlsx";
import type { Paths } from "@agentic-office/host/state";
import { nowText } from "./folder.ts";
import { keptCharts, numbersNow } from "./kept-charts.ts";
import { keptLooks } from "./kept-looks.ts";
import { newKept, type NewKept, type Wrote } from "./kept-new.ts";
import { cellsUnwritten, headedNow, secondsKept, type Seconds } from "./kept-second.ts";
import { shownAnew, wholeAnew, type Turned } from "./kept-shown.ts";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import type { Sent } from "./send.ts";

export const keyOf = (p: Parsed): string | null =>
  p.kind === "cell" || p.kind === "range"
    ? p.key
    : p.kind === "row"
      ? rowKey(p.row)
      : p.kind === "note"
        ? noteKey(p)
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

/** The folder's files that hold lines the save did not write, and the lines of each of the agent's sheet files none holds. */
export interface Held {
  readonly files: ReadonlyMap<string, string>;
  readonly lost: ReadonlyMap<string, ReadonlySet<number>>;
}

export function keptLines(
  p: Paths,
  before: WorkbookLayout,
  after: WorkbookLayout,
  changed: readonly string[],
  problems: readonly Problem[],
  sent: Sent,
): Held {
  const whole = keptWhole(p, before, after, changed, problems, sent);
  const lost = new Map<string, Set<number>>();
  if (sent.applied.length === 0) return { files: whole, lost };
  const lines = new Map<string, Set<number>>();
  const note = (file: string, line: number | null): void => {
    if (line !== null) lines.set(file, new Set([...(lines.get(file) ?? []), line]));
  };
  // A line the agent removed is in the file no more: the number its edit names is the layout's, not the file's.
  for (const x of problems) if (x.anew !== true) for (const l of [x.line, ...(x.also ?? [])]) note(x.file, l);
  for (const r of sent.refused)
    if (r.edit.from.gone !== true) for (const l of r.edit.from.lines) note(r.edit.from.file, l);
  const out = whole;
  const named = nowNamed(before.model, after.model);
  const sheets = sheetFilesNow(before, after);
  const waits = problems.flatMap((x) => (x.waits === true ? [sheets(x.file).path] : []));
  for (const path of changed) {
    const held = sheets(path).path;
    const text = waits.includes(held) ? nowText(p, path) : null;
    const [was, laid] = [sheets(path).was, after.sheets.get(held)];
    if (text !== null) out.set(held, was === undefined || laid === undefined ? text : wholeAnew(text, was, laid));
  }
  const charts = lines.get("charts.md");
  const [fresh, now] = [after.files.get("charts.md")?.text, nowText(p, "charts.md")];
  if (!out.has("charts.md") && charts !== undefined && fresh !== undefined && now !== null) {
    const numbers = numbersNow(before.files.get("charts.md")?.text ?? "", sent.applied.flatMap((a) => a.edits));
    out.set("charts.md", keptCharts(fresh, now, charts, named, numbers));
  }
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
    const { text, kept } = sheetKept({ path, now, keep, made: held.was === undefined, was, laid, fresh, problems, sent });
    if (kept.size > 0) out.set(held.path, text);
    const waiting = problems.flatMap((x) => (x.file === path && x.anew === true && x.line !== null ? [x.line] : []));
    // A sort line not made goes back in the file last (sorts-last.ts).
    const sorts = new Set(parseSheet(now).flatMap((x) => (x.kind === "sort" ? [x.line] : [])));
    lost.set(path, new Set([...keep, ...waiting].filter((l) => !kept.has(l) && !sorts.has(l))));
  }
  const names = [...before.sheets].flatMap(([path, s]) => (waits.includes(sheets(path).path) ? [s.name] : []));
  const going = new Set(problems.flatMap((x) => (x.going === true ? [before.sheets.get(x.file)?.name ?? ""] : [])));
  for (const path of names.length === 0 ? [] : ["format.md", "charts.md"]) {
    const [laid, now] = [out.get(path) ?? after.files.get(path)?.text, nowText(p, path)];
    if (changed.includes(path) && laid !== undefined && now !== null)
      out.set(path, keptSections(laid, now, names.filter((s) => !going.has(s) || now.includes(`## ${s}\n`)), named));
  }
  return { files: out, lost };
}

/** A sheet's file laid out anew, `fresh`, with the lines of the agent's file `now` that it can take back; those lines. */
function sheetKept(x: {
  readonly path: string;
  readonly now: string;
  readonly keep: ReadonlySet<number>;
  /** Whether the save made the sheet, whose file was then read against no layout. */
  readonly made: boolean;
  readonly was: SheetLayout;
  readonly laid: SheetLayout;
  readonly fresh: string;
  readonly problems: readonly Problem[];
  readonly sent: Sent;
}): { readonly text: string; readonly kept: ReadonlySet<number> } {
  const { path, keep, was, laid, problems } = x;
  const lines = x.now.replace(/\n$/u, "").split("\n");
  const base = x.made ? undefined : was;
  const { parsed, refused } = listsBeside(parseSheet(x.now), base);
  const { fills } = newLinesOf(parsed, was, lines);
  const made = moves(x.sent, was.name);
  const wrote: Wrote = { path, sheet: was.name, lines, parsed, fills, keep, made, problems, refused: x.sent.refused, was, laid };
  const [news, seconds] = [newKept(wrote), secondsKept(wrote, refused)];
  const skip = new Set([...news.notes, ...seconds.lines]);
  const { agent, heads, kept } = agentLines(wrote, skip, base);
  for (const [key, text] of news.cells) if (!agent.has(key)) agent.set(key, text);
  return {
    text: placedLines(x.fresh, { agent, heads, news, seconds }, laid),
    kept: new Set([...kept, ...news.kept, ...seconds.kept]),
  };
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
 * nor here one that fills a line of an insert the save did not make, whose number is another line's (kept-new.ts).
 */
function agentLines(
  w: Wrote,
  skip: ReadonlySet<number>,
  base: SheetLayout | undefined,
): Pick<Mine, "heads"> & { readonly agent: Map<string, string>; readonly kept: ReadonlySet<number> } {
  const [agent, heads, kept] = [new Map<string, string>(), new Map<string, Headed>(), new Set<number>()];
  const [turned, unwritten] = [{ was: w.was, laid: w.laid, made: w.made }, cellsUnwritten(w)];
  const [left, cells] = [leftsOf(w.parsed, base), new Set(w.parsed.flatMap((p) => (p.kind === "cell" ? [p.key] : [])))];
  const spanOf = (x: Row, to: number, fill: boolean): Span | null => {
    if (fill) return span(w.was, origin(to, "rows", w.made) ?? to);
    const held = base === undefined ? null : span(base, x.row);
    return held ?? { left: left(x.row), right: left(x.row) + x.cells.length - 1 };
  };
  const headed = headedRows(w.parsed);
  const late = new Set(w.refused.flatMap(({ edit: e }) => (e.from.file === w.path && newLine(e) ? e.from.lines : [])));
  let insert = 0;
  for (const x of w.parsed) {
    // The lines that fill an insert's lines stand right under it.
    if (x.kind === "structure") insert = x.line;
    if (!w.keep.has(x.line) || !keyed(x) || skip.has(x.line)) continue;
    // Of a line of a list beside another's rows, the cells written stand in the fresh layout.
    const of = x.kind === "cell" ? x.of : undefined;
    if (of !== undefined && !unwritten(x)) continue;
    const fill = w.fills.get(x.line);
    if (fill !== undefined && !w.made.some((e) => e.from.file === w.path && e.from.lines.includes(insert))) continue;
    // A range over new lines, and a formula that names them from another line, hold for no one cell the folder shows.
    if (late.has(x.line) && (fill === undefined || x.kind === "range")) continue;
    const text = of === undefined || x.kind !== "cell" ? (w.lines[x.line - 1] ?? "") : `${x.key}: ${x.text}`;
    const there = w.made.length === 0 ? text : keptAt(text, x, fill, w.made, w.sheet);
    const q = there === null ? undefined : parseSheet(there)[0];
    const key = q === undefined ? null : keyOf(q);
    if (key === null || there === null) continue;
    const over = x.kind === "row" ? headed.get(x.row) : undefined;
    const shows = fill === undefined ? shownAnew(there, x, over, turned) : there;
    const own = (col: number): boolean => fill === undefined && cells.has(cellKey(x.kind === "row" ? x.row : 0, col));
    const mine = x.kind === "row" && q?.kind === "row" ? recut(shows, q.row, spanOf(x, q.row, fill !== undefined), own, turned) : shows;
    if (mine === null) continue;
    agent.set(key, mine);
    kept.add(x.line);
    const head = headedNow(over, w.made);
    if (head !== null) heads.set(key, head);
  }
  return { agent, heads, kept };
}

/** The agent's lines a file laid out anew takes back, by the key each has there, with the headings row lines stood under. */
interface Mine {
  readonly agent: ReadonlyMap<string, string>;
  readonly heads: ReadonlyMap<string, Headed>;
  readonly news: NewKept;
  readonly seconds: Seconds;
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
 * save takes it again; a row line there under its heading, unless a block of its columns ends right above it.
 */
function placedLines(fresh: string, { agent, heads, news, seconds }: Mine, laid: SheetLayout): string {
  const freshLines = fresh.replace(/\n$/u, "").split("\n");
  const parsed = parseSheet(fresh);
  const keys = new Set(parsed.map((x) => keyOf(x) ?? ""));
  const orphans = [...agent]
    .filter(([key]) => !keys.has(key))
    .map(([key, text]) => {
      const p = parseSheet(text)[0];
      const row = p === undefined ? null : rowOf(p, text);
      const h = heads.get(key);
      const read = laid.blocks.some((b) => b.left === h?.left && row !== null && b.top <= row && row <= b.bottom + 1);
      return { text, row, head: h === undefined || read ? null : headingLine(h) };
    })
    .toSorted((a, b) => (a.row ?? Infinity) - (b.row ?? Infinity));
  const out: string[] = [];
  const place = (o: (typeof orphans)[number]): void => {
    if (o.head !== null && o.head !== out.findLast((l) => l.startsWith("## "))) out.push(o.head);
    out.push(o.text);
  };
  let waits: readonly string[] = [];
  for (const x of parsed) {
    const line = freshLines[x.line - 1] ?? "";
    const row = rowOf(x, line);
    // The `+ |` lines that go below a row stand under its line and the notes on it.
    if (x.kind !== "note") {
      out.push(...waits);
      waits = x.kind === "row" ? (news.under.get(x.row) ?? []) : [];
    }
    for (let o = orphans[0]; o !== undefined && row !== null && (o.row ?? Infinity) < row; o = orphans[0]) {
      place(o);
      orphans.shift();
    }
    const mine = agent.get(keyOf(x) ?? "");
    out.push(mine ?? line);
    // A kept cell or range line stands over values of the formula the file still holds there: it says so.
    const still = mine === undefined || mine === line || x.kind === "row" ? null : stillLine(line);
    if (still !== null) out.push(still);
    out.push(...(seconds.after.get(keyOf(x) ?? "") ?? []));
  }
  out.push(...waits);
  orphans.forEach(place);
  out.push(...seconds.end, ...news.end);
  return `${out.join("\n")}\n`;
}

type Row = Extract<Parsed, { kind: "row" }>;

/** The columns a row line's cells stand in, first and last. */
interface Span {
  readonly left: number;
  readonly right: number;
}

/** A block's columns at a layout for a row; null when no block holds the row. */
function span(l: SheetLayout, row: number): Span | null {
  const b = blockOf(l.blocks, row);
  return b === undefined ? null : { left: b.left, right: b.right };
}

/**
 * The agent's row line, at the row the save left it, cut to the row's block as the save left it: the cells of the
 * columns the line was read in, `old`, are the agent's, each in the column the save's inserts and deletes left it, and
 * every other cell is the fresh layout's, as is an empty one that a line of the file's `own` names. Unchanged when the
 * block has those columns; null when the line holds a cell left of the new block, which a row line there cannot say.
 */
function recut(
  mine: string,
  row: number,
  old: Span | null,
  own: (col: number) => boolean,
  { laid, made }: Turned,
): string | null {
  const [fresh, p, entry] = [span(laid, row), parseSheet(mine)[0], laid.entries.get(rowKey(row))];
  if (old === null || fresh === null || p?.kind !== "row" || entry?.kind !== "row") return mine;
  const wide = made.some((e) => (e.kind === "insert" || e.kind === "delete") && e.axis === "cols");
  if (!wide && old.left === fresh.left && old.right === fresh.right) return mine;
  const has = new Map<number, string>();
  for (let col = old.left; col <= Math.max(old.right, old.left + p.cells.length - 1); col++) {
    const [to, text] = [mapped(col, "cols", made), p.cells[col - old.left] ?? ""];
    if (to !== null && !(text === "" && own(col))) has.set(to, text);
  }
  if ([...has].some(([col, t]) => col < fresh.left && t !== "")) return null;
  const cells: string[] = [];
  for (let col = fresh.left; col <= Math.max(fresh.right, ...has.keys()); col++)
    cells.push(has.get(col) ?? entry.cells[col - entry.left] ?? "");
  while (cells.at(-1) === "") cells.pop();
  return `${row} |${cells.map((t) => ` ${t}`).join(" |")}`;
}
