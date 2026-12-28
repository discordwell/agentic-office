// book.md against its layout: the sheet ops a changed line asks for, in the order sheet.tabs takes them (renames,
// adds, moves, hides and shows, deletes), and each sheet's frozen panes and printing. A sheet is named as it was laid
// out, or by the name an earlier op of the call gave it. Only a removed line deletes a sheet: a line refused leaves
// its sheet as it is.
import type { FreezeInput, PrintInput, TabItem } from "@agentic-office/contracts";
import { columnLetters, parseA1, type PageSettings } from "@agentic-office/types";
import { pageChanges, paperNamed } from "../../core/printing/index.ts";
import { NO_PRINT } from "../../core/sml/index.ts";
import { BOOK, from, linesOf, type Held, type Line, type Look } from "./book-lines.ts";
import { OPENS, type SheetLine } from "./book.ts";
import { copyFaults } from "./copy-lines.ts";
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
  return { freeze, print: printEdit(was, now) };
}

/** What a sheet's line changes of how it prints, and nothing it leaves; null where it changes nothing. */
function printEdit(was: Look, now: Look): PrintInput | null {
  const t = now.titleRows;
  const titles = t === null ? null : t.first === t.last ? String(t.first) : `${t.first}:${t.last}`;
  const c = now.titleCols;
  const left = c === null ? null : `${columnLetters(c.first)}:${columnLetters(c.last)}`;
  const differs = (a: unknown, b: unknown): boolean => JSON.stringify(a) !== JSON.stringify(b);
  const page: { -readonly [K in keyof PageSettings]?: PageSettings[K] } = pageChanges(was.page, now.page);
  // A sheet always prints on some paper: a line that names none leaves it on the one it has.
  if (page.paper === null) delete page.paper;
  const print: PrintInput = {
    ...(differs(was.titleRows, t) ? { repeatRows: titles } : {}),
    ...(differs(was.titleCols, c) ? { repeatCols: left } : {}),
    ...(was.fitWidth === now.fitWidth ? {} : { fitWidth: now.fitWidth }),
    ...(was.landscape === now.landscape ? {} : { landscape: now.landscape }),
    ...(Object.keys(page).length > 0 ? { page } : {}),
  };
  return Object.keys(print).length === 0 ? null : print;
}

const NONE: Look = {
  hidden: false,
  frozen: null,
  titleRows: null,
  titleCols: null,
  fitWidth: false,
  landscape: false,
  page: NO_PRINT.page,
  opens: false,
};

/** The order sheet.tabs takes ops in, then the views. */
function rank(e: SheetEdit): number {
  if (e.kind !== "tab") return 7;
  const i = e.item;
  if (i.rename !== undefined) return 0;
  if (i.add !== undefined) return 1;
  if (i.move !== undefined) return 2;
  // A sheet shown first can be opened on, and another then hidden: a workbook always shows one, and opens on it.
  if (i.unhide !== undefined) return 3;
  if (i.open !== undefined) return 4;
  return i.hide !== undefined ? 5 : 6;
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

/** The lines whose print area is a formula the sheet does not have: one is kept as the file holds it, never written. */
const areaFaults = (base: readonly SheetLine[], read: readonly Line[]): { line: Line; why: string }[] =>
  read.flatMap((l) => {
    const area = l.look.page.area;
    return area?.startsWith("=") !== true || base.some((b) => b.page.area === area)
      ? []
      : [{ line: l, why: "the cells that print are written as ranges: prints only A1:F40" }];
  });

/** Why a line whose only change takes its sheet's paper off changes nothing; null for another line. */
const paperKept = (b: SheetLine, l: Line, edits: readonly SheetEdit[]): string | null =>
  edits.length > 0 || b.page.paper === null || l.look.page.paper !== null
    ? null
    : `a sheet prints on some paper, so ${b.name} stays on ${paperNamed(b.page.paper).name}: write the paper it is to print on in its place, A4, Letter, Legal or A3`;

/** The sheet the lines ask the file to open on, where another is; and each line that asks and cannot have it. */
function opened(base: readonly SheetLine[], lines: readonly Line[]): { edits: SheetEdit[]; problems: Problem[] } {
  const was = (l: Line): SheetLine | null => base.find((b) => b.n === l.n) ?? null;
  const why = (l: Line): Problem["why"] => l.look.hidden
    ? `${l.name} is hidden, and a file opens on a sheet that shows: take one of the two off its line`
    : `a file opens on one sheet, and another line asks for it too: leave \` · ${OPENS}\` on the one it is to open on`;
  const [asked, rest] = [[] as Line[], [] as Line[]];
  for (const l of lines.filter((x) => x.look.opens && was(x)?.opens !== true))
    (l.look.hidden || asked.length > 0 ? rest : asked).push(l);
  return {
    edits: asked.map((l) => ({ kind: "tab", item: { open: l.name }, from: from(l, was(l)) })),
    problems: rest.map((l) => ({ file: BOOK, line: l.line, text: l.text, why: why(l) })),
  };
}

/** Why the word taken off the line of the sheet the file opens on, and put on no other, changes nothing. */
function openKept(base: readonly SheetLine[], lines: readonly Line[]): Problem[] {
  const b = base.find((x) => x.opens);
  const l = lines.find((x) => x.n === b?.n);
  if (b === undefined || l === undefined || base.length === 1 || lines.some((x) => x.look.opens)) return [];
  const why = `a file opens on one of its sheets, so this one still opens on ${b.name}: write \` · ${OPENS}\` at the end of the line of the sheet it is to open on`;
  return [{ file: BOOK, line: l.line, text: l.text, why }];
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
  const said = linesOf(text, problems, refused);
  for (const { line, why } of copyFaults(base, said)) {
    refused.push(line);
    problems.push({ file: BOOK, line: line.line, text: line.text, why });
  }
  const all = said.filter((l) => l.copy === null);
  const clashes = clashesOf(base, all, files);
  for (const c of clashes)
    problems.push({ file: BOOK, line: c.line.line, text: c.line.text, why: clashWhy(c) });
  const clear = all.filter((l) => !clashes.some((c) => c.line === l));
  const faults = [...nameFaults(base, clear), ...areaFaults(base, clear)];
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
    const own = lineEdits(b, l);
    for (const x of own) edits.push(x);
    const kept = paperKept(b, l, own);
    if (kept !== null) problems.push({ file: BOOK, line: l.line, text: l.text, why: kept });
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
  const opens = opened(base, lines);
  for (const x of opens.edits) edits.push(x);
  for (const x of opens.problems) problems.push(x);
  if (edits.length === 0 && problems.length === 0) problems.push(...openKept(base, lines));
  // A refused line that would add a sheet: the lines that need the sheet wait for it (waiting.ts).
  const names = new Set([...base, ...lines].map((b) => b.name));
  const waits = refused.flatMap((r) => (names.has(r.name) ? [] : [{ name: r.name, line: r.line }]));
  return { edits: edits.toSorted((a, b) => rank(a) - rank(b)), problems, waits, clashes };
}
