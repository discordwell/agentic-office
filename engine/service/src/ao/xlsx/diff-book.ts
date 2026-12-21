// book.md against its layout: the sheet ops a changed line asks for, in the order sheet.tabs takes them (renames,
// adds, moves, hides and shows, deletes), and each sheet's frozen panes and printing. A sheet is named as it was laid
// out, or by the name an earlier op of the call gave it. Only a removed line deletes a sheet: a line refused leaves
// its sheet as it is.
import type { FreezeInput, PrintInput, TabItem } from "@agentic-office/contracts";
import { columnLetters, parseA1 } from "@agentic-office/types";
import { BOOK, from, linesOf, type Held, type Line, type Look } from "./book-lines.ts";
import type { SheetLine } from "./book.ts";
import type { Problem, SheetEdit } from "./edits.ts";
import { clashesOf, clashWhy, nameFaults, type Clash, type SheetFiles } from "./sheet-names.ts";
import type { Waiting } from "./waiting.ts";

/** The moves that put the sheets in `want`'s order, from `now`. */
function moves(now: string[], want: readonly string[]): TabItem[] {
  const out: TabItem[] = [];
  for (const [k, name] of want.entries()) {
    if (now[k] === name) continue;
    out.push({ move: name, after: k === 0 ? "" : (want[k - 1] ?? "") });
    now.splice(now.indexOf(name), 1);
    now.splice(k, 0, name);
  }
  return out;
}

function viewEdit(was: Look, now: Look): { freeze: FreezeInput | null; print: PrintInput | null } {
  let freeze: FreezeInput | null = null;
  if (was.frozen !== now.frozen) {
    const p = now.frozen === null ? null : parseA1(now.frozen);
    freeze =
      p === null || !p.ok
        ? { rows: 0, columns: 0 }
        : { rows: p.range.top - 1, columns: p.range.left - 1 };
  }
  const t = now.titleRows;
  const titles = t === null ? null : t.first === t.last ? String(t.first) : `${t.first}:${t.last}`;
  const c = now.titleCols;
  const left = c === null ? null : `${columnLetters(c.first)}:${columnLetters(c.last)}`;
  const cols = JSON.stringify(was.titleCols) !== JSON.stringify(c);
  const changed =
    cols ||
    JSON.stringify(was.titleRows) !== JSON.stringify(t) ||
    was.fitWidth !== now.fitWidth ||
    was.landscape !== now.landscape;
  const print = changed
    ? {
        repeatRows: titles,
        ...(cols ? { repeatCols: left } : {}),
        fitWidth: now.fitWidth,
        landscape: now.landscape,
      }
    : null;
  return { freeze, print };
}

const NONE: Look = {
  hidden: false,
  frozen: null,
  titleRows: null,
  titleCols: null,
  fitWidth: false,
  landscape: false,
};

/** The order sheet.tabs takes ops in, then the views. */
function rank(e: SheetEdit): number {
  if (e.kind !== "tab") return 5;
  const i = e.item;
  if (i.rename !== undefined) return 0;
  if (i.add !== undefined) return 1;
  if (i.move !== undefined) return 2;
  return i.delete !== undefined ? 4 : 3;
}

/**
 * The lines with the number of the sheet each stands for, null for a new sheet. A line that names a sheet of the
 * layout is that sheet, wherever it stands; the first, when two do. A name the layout lacks renames the sheet whose
 * number the line carries, when no line names that sheet and no other new name carries its number, and the name has no
 * file of its own beside the sheet's; any other line is a new sheet.
 */
function sheetsOf(base: readonly SheetLine[], read: readonly Line[], files: SheetFiles): Line[] {
  const byName = new Map(base.map((b) => [b.name, b.n] as const));
  const gone = new Set(base.map((b) => b.n));
  const own = read.map((l) => {
    const n = byName.get(l.name);
    if (n === undefined || !gone.has(n)) return null;
    gone.delete(n);
    return n;
  });
  const renames = read.flatMap((l) => {
    const was = base.find((b) => b.n === l.n);
    const its = was !== undefined && gone.has(was.n) && !byName.has(l.name);
    return its && !files.beside(was.name, l.name) ? [was.n] : [];
  });
  const renamed = (l: Line): number | null =>
    l.n !== null && !byName.has(l.name) && renames.filter((n) => n === l.n).length === 1
      ? l.n
      : null;
  return read.map((l, k) => ({ ...l, n: own[k] ?? renamed(l) }));
}

/** A laid-out sheet's rename, hide or show, and panes and printing, as its line now asks. */
function lineEdits(b: SheetLine, l: Line): SheetEdit[] {
  const edits: SheetEdit[] = [];
  if (l.name !== b.name)
    edits.push({ kind: "tab", item: { rename: b.name, to: l.name }, from: from(l, b) });
  if (l.look.hidden !== b.hidden) {
    const item = l.look.hidden ? { hide: l.name } : { unhide: l.name };
    edits.push({ kind: "tab", item, from: from(l, b) });
  }
  const v = viewEdit(b, l.look);
  if (v.freeze !== null || v.print !== null)
    edits.push({ kind: "view", sheet: b.name, ...v, from: from(l, b) });
  return edits;
}

export function bookEdits(
  base: readonly SheetLine[],
  used: ReadonlyMap<string, string>,
  text: string,
  files: SheetFiles,
): {
  readonly edits: SheetEdit[];
  readonly problems: Problem[];
  readonly waits: Waiting[];
  readonly clashes: readonly Clash[];
} {
  const problems: Problem[] = [];
  const refused: Held[] = [];
  const all = linesOf(text, problems, refused);
  const clashes = clashesOf(base, all, files);
  for (const c of clashes)
    problems.push({ file: BOOK, line: c.line.line, text: c.line.text, why: clashWhy(c) });
  const clear = all.filter((l) => !clashes.some((c) => c.line === l));
  const faults = nameFaults(base, clear);
  for (const { line: l, why } of faults) {
    refused.push(l);
    problems.push({ file: BOOK, line: l.line, text: l.text, why });
  }
  const lines = sheetsOf(
    base,
    clear.filter((l) => !faults.some((f) => f.line === l)),
    files,
  );
  const held = new Set([
    ...refused.map((r) => base.find((b) => b.name === r.name)?.n ?? r.n),
    ...clashes.flatMap((c) => [c.was.n, c.has.n]),
  ]);
  const byN = new Map(lines.flatMap((l) => (l.n === null ? [] : [[l.n, l] as const])));
  const edits: SheetEdit[] = [];
  const order: string[] = [];
  for (const b of base) {
    const l = byN.get(b.n);
    if (l === undefined && held.has(b.n)) continue;
    if (l === undefined) {
      const item = { delete: b.name, expect: used.get(b.name) ?? "" };
      edits.push({ kind: "tab", item, from: from(null, b) });
      continue;
    }
    order.push(l.name);
    edits.push(...lineEdits(b, l));
  }
  for (const [k, l] of lines.entries()) {
    if (l.n !== null) continue;
    const after = k === 0 ? "" : (lines[k - 1]?.name ?? "");
    const said = { ...from(l, null), after: `${l.name} added` };
    edits.push({ kind: "tab", item: { add: l.name, after }, from: said });
    order.splice(after === "" ? 0 : order.indexOf(after) + 1, 0, l.name);
    if (l.look.hidden) edits.push({ kind: "tab", item: { hide: l.name }, from: from(l, null) });
    const v = viewEdit(NONE, l.look);
    if (v.freeze !== null || v.print !== null)
      edits.push({ kind: "view", sheet: l.name, ...v, from: from(l, null) });
  }
  for (const item of moves(
    order,
    lines.map((l) => l.name),
  ))
    edits.push({
      kind: "tab",
      item,
      from: { file: BOOK, lines: [], before: "", after: `${item.move ?? ""} moved` },
    });
  // A refused line that would add a sheet: the lines that need the sheet wait for it (waiting.ts).
  const names = new Set([...base, ...lines].map((b) => b.name));
  const waits = refused.flatMap((r) => (names.has(r.name) ? [] : [{ name: r.name, line: r.line }]));
  return { edits: edits.toSorted((a, b) => rank(a) - rank(b)), problems, waits, clashes };
}
