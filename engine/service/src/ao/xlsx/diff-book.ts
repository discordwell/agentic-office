// book.md against its layout: the sheet ops a changed line asks for, in the order sheet.tabs takes them (renames,
// adds, moves, hides and shows, deletes), and each sheet's frozen panes and printing. A sheet is named as it was laid
// out, or by the name an earlier op of the call gave it. Only a removed line deletes a sheet: a line refused leaves
// its sheet as it is.
import type { FreezeInput, PrintInput, TabItem } from "@agentic-office/contracts";
import { columnLetters, columnNumber, parseA1 } from "@agentic-office/types";
import { bookLine, type SheetLine } from "./book.ts";
import type { Problem, SheetEdit } from "./edits.ts";
import type { Waiting } from "./waiting.ts";

type Look = Omit<SheetLine, "n" | "name">;
type Held = Pick<Line, "n" | "name" | "line">;
interface Line {
  readonly line: number;
  readonly n: number | null;
  readonly name: string;
  readonly look: Look;
  readonly text: string;
}

const PATH = "book.md";
const TITLES = /^prints rows? (\d+)(?: to (\d+))? atop each page$/u;
const LEFT = /^prints columns? ([A-Z]{1,3})(?: to ([A-Z]{1,3}))? at the left of each page$/iu;

/** The words after a name as a sheet's look, or the first word no form takes. */
function lookOf(words: readonly string[]): Look | string {
  const look = {
    hidden: false,
    frozen: null as string | null,
    titleRows: null as Look["titleRows"],
    titleCols: null as Look["titleCols"],
    fitWidth: false,
    landscape: false,
  };
  for (const w of words) {
    const titles = TITLES.exec(w);
    const left = LEFT.exec(w);
    if (w === "hidden") look.hidden = true;
    else if (w === "one page wide") look.fitWidth = true;
    else if (w === "landscape") look.landscape = true;
    else if (w.startsWith("frozen at ")) look.frozen = w.slice(10).trim().toUpperCase();
    else if (titles !== null)
      look.titleRows = { first: Number(titles[1]), last: Number(titles[2] ?? titles[1]) };
    else if (left !== null) {
      const [a, z] = [columnNumber(left[1] ?? ""), columnNumber(left[2] ?? left[1] ?? "")];
      if (z < a) return w;
      look.titleCols = { first: a, last: z };
    } else return w;
  }
  return look;
}

/** The file's sheet lines; `held` takes each line refused, whose sheet stays as it is. */
function linesOf(text: string, problems: Problem[], held: Held[]): Line[] {
  const out: Line[] = [];
  for (const [k, raw] of text.replace(/\n$/u, "").split("\n").entries()) {
    const t = raw.trim();
    if (t === "" || t.startsWith("#")) continue;
    const m = /^(\d+)\.\s+(.*)$/u.exec(t);
    const [name = "", ...words] = (m === null ? t : (m[2] ?? "")).split(" · ").map((w) => w.trim());
    const look = lookOf(words);
    if (typeof look === "string") {
      held.push({ n: m === null ? null : Number(m[1]), name, line: k + 1 });
      problems.push({
        file: PATH,
        line: k + 1,
        text: t,
        why: `"${look}" is no word of a sheet's line: hidden, frozen at A5, prints row 1 atop each page, prints column A at the left of each page, one page wide, landscape`,
      });
      continue;
    }
    out.push({ line: k + 1, n: m === null ? null : Number(m[1]), name, look, text: t });
  }
  return out;
}

const from = (l: Line | null, base: SheetLine | null): SheetEdit["from"] => ({
  file: PATH,
  lines: l === null ? [] : [l.line],
  before: base === null ? "" : bookLine(base),
  after: l?.text ?? "",
});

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
 * number the line carries, when no line names that sheet and no other new name carries its number; any other line is
 * a new sheet.
 */
function sheetsOf(base: readonly SheetLine[], read: readonly Line[]): Line[] {
  const byName = new Map(base.map((b) => [b.name, b.n] as const));
  const gone = new Set(base.map((b) => b.n));
  const own = read.map((l) => {
    const n = byName.get(l.name);
    if (n === undefined || !gone.has(n)) return null;
    gone.delete(n);
    return n;
  });
  const renames = read.flatMap((l) =>
    l.n !== null && !byName.has(l.name) && gone.has(l.n) ? [l.n] : [],
  );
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
): { readonly edits: SheetEdit[]; readonly problems: Problem[]; readonly waits: Waiting[] } {
  const problems: Problem[] = [];
  const refused: Held[] = [];
  const lines = sheetsOf(base, linesOf(text, problems, refused));
  const held = new Set(refused.map((r) => base.find((b) => b.name === r.name)?.n ?? r.n));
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
      from: { file: PATH, lines: [], before: "", after: `${item.move ?? ""} moved` },
    });
  // A refused line that would add a sheet: the lines that need the sheet wait for it (waiting.ts).
  const names = new Set(base.map((b) => b.name));
  const waits = refused.flatMap((r) => (names.has(r.name) ? [] : [{ name: r.name, line: r.line }]));
  return { edits: edits.toSorted((a, b) => rank(a) - rank(b)), problems, waits };
}
