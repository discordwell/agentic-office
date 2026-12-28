// A workbook save's receipt lines for the lines it wrote, each in the folder's words and grouped by its file and line,
// and for the lines it did not write, each with its whole reason.
import {
  columnPut,
  EACH,
  linesMoved,
  lookPlace,
  viewPlace,
  mapped,
  newLine,
  whyNot,
  type From,
  type Problem,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import { shownFormula } from "@agentic-office/service/core/formula";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, parseA1, type Area } from "@agentic-office/types";
import { carriedOnce } from "./carried.ts";
import { fillShows } from "./fill-shows.ts";
import { goneLine, lookLine, lostLine, nowAt, type Folders } from "./lines-now.ts";
import { signerOf } from "./notes-signed.ts";
import { blocksOnce, readsText, type Blocks } from "./reads-columns.ts";
import { likeWhy, type NotWritten } from "./refused-once.ts";
import type { Sent } from "@agentic-office/service/folder/xlsx";
import { toldOnce } from "./told-once.ts";

/** Lines written that the receipt names one by one; past this many it counts the rest. */
const NAMED = 14;

const where = (f: From): string => {
  const [a, z] = [f.lines[0], f.lines.at(-1)];
  if (a === undefined) return f.file;
  return a === z ? `${f.file} line ${a}` : `${f.file} lines ${a} to ${z}`;
};
const shortText = (s: string): string => (s.length > 70 ? `${s.slice(0, 67)}…` : s);

/**
 * The sheet a format.md line's look went on, which the line itself does not name, in a workbook of two sheets or more:
 * " (sheet Sheet1)", by the name `named` gives it.
 */
const onSheet = (e: SheetEdit, many: boolean, named = (s: string): string => s): string =>
  many && (e.kind === "look" || e.kind === "lines") && e.from.file === "format.md" ? ` (sheet ${named(e.sheet)})` : "";

/** Ranges by name, the first three and a count of the rest. */
const cellsNamed = (ranges: readonly string[]): string =>
  ranges.length <= 3
    ? ranges.join(", ")
    : `${ranges.slice(0, 3).join(", ")} and ${ranges.length - 3} ranges more`;

/** A cell's content as its line gives it: a formula without the value its line shows after it, any other text whole. */
const content = (t: string): string => (t.startsWith("=") ? (t.split(" → ")[0] ?? "") : t);

/** A look line's words but those the save did not write, which the receipt names apart with why. */
function lookWritten(f: From, refused: readonly string[]): string {
  const [was, now] = [f.before.split(" · "), f.after.split(" · ")];
  if (refused.length === 0 || f.after === "") return f.after === "" ? `${f.before} removed` : f.after;
  const wrote = now.filter((w) => !refused.includes(w));
  return wrote.length > 0 ? wrote.join(" · ") : `${was.filter((w) => !now.includes(w)).join(" · ")} removed`;
}

/**
 * After a `top border` or a `bottom border` over several rows, that each row has its line: a person who draws one over
 * a selection has it on the first row or the last alone.
 */
function ruledRows(t: Extract<SheetEdit, { kind: "look" }>["target"]): string {
  const p = parseA1(t.range);
  const b = typeof t.border === "object" ? t.border : {};
  const [over, under] = [b.top != null && b.left == null, b.bottom != null && b.left == null];
  const rows = p.ok ? p.range.bottom - p.range.top + 1 : 1;
  if (rows === 1 || !(over || under)) return "";
  const side = over && under ? "over and under" : over ? "over" : "under";
  return `, a line ${side} each of its ${rows} rows`;
}

/**
 * One edit as the receipt says it was written, but for the words of its look line `refused` names; a formula that goes
 * on from the cell `above` names that cell, and a note names who signed it, `by`.
 */
function writtenText(
  e: SheetEdit,
  refused: readonly string[] = [],
  {
    above = null,
    by = e.kind === "note" ? e.author : undefined,
  }: { above?: string | null; by?: string | undefined } = {},
): string {
  const f = e.from;
  switch (e.kind) {
    case "set":
      if (e.down !== undefined)
        return `${e.down.line} (new column) filled with ${e.down.formula}, the rows inserted among them too`;
      return `${e.at} ${e.under !== undefined ? `(new ${e.under.axis === "rows" ? "row" : "column"})` : f.before === "" ? "(empty)" : shortText(content(f.before))} → ${above !== null ? `the formula of ${above}, carried down` : f.after === "" ? "(empty)" : shortText(content(f.after))}`;
    case "fill":
      return `${e.range} filled with ${above === null ? e.formula : `the formula of ${above}, carried down`}`;
    case "note":
      if (e.link === true)
        return e.text === null
          ? `link on ${e.at} taken off`
          : `link on ${e.at} ${f.before === "" ? "added" : "changed"}: ${shortText(e.text)}`;
      return e.text === null
        ? `note on ${e.at} deleted`
        : `note on ${e.at} ${f.before === "" ? "added" : "changed"}${by === undefined ? "" : `, by ${by}`}`;
    case "insert":
      return `${lines(e.count, e.axis)} inserted after ${e.axis === "rows" ? `row ${e.after}` : `column ${columnLetters(Math.max(1, e.after))}`}`;
    case "delete": {
      const name = (n: number): string => (e.axis === "rows" ? String(n) : columnLetters(n));
      const span = e.last === e.first ? name(e.first) : `${name(e.first)} to ${name(e.last)}`;
      return `${e.axis === "rows" ? "row" : "column"}${e.last === e.first ? "" : "s"} ${span} deleted`;
    }
    case "look": {
      // A format.md line's shown words set from another cell that has them name that cell; a border no cell had to
      // copy says what was drawn.
      const c = e.copied;
      const how =
        c === undefined ? "" : `, ${c.words.join(" · ")} on ${cellsNamed(c.to)} copied from ${c.from}`;
      const drawn =
        e.target.border === true
          ? `, border drawn on ${e.target.range} as a thin line in the automatic colour on each edge, as no cell had one to copy`
          : ruledRows(e.target);
      // A look the save gives a cell with its state (state-looks.ts) is said whole.
      const said = lookWritten(f, refused);
      return (f.file === "format.md" ? shortText(said) : said) + how + drawn;
    }
    case "chart": {
      const was = / · at ([^ ·]+)/u.exec(f.before)?.[1];
      const n = e.item.edit;
      const moved =
        n === undefined || e.item.at === undefined || was === undefined
          ? ""
          : `; chart ${n} moved from ${was} to ${e.item.at}`;
      return shortText(f.after === "" ? `${f.before} removed` : f.after) + moved;
    }
    case "lines":
      return shortText(f.after);
    case "tab":
    case "view":
    case "rule":
    case "sort":
      return shortText(f.after === "" ? `${f.before} removed` : f.after);
  }
}

/**
 * Where a fill or a cell the save wrote is, as the file now numbers its lines: a fill grown by the lines the save
 * inserted inside it, which take its formula; null where a delete took its first or last line.
 */
function fillNow(e: { readonly sheet: string; readonly range: string }, written: readonly SheetEdit[]): Area | null {
  const moves = linesMoved(written, e.sheet);
  const p = parseA1(e.range);
  if (!p.ok) return null;
  const r = p.range;
  const [top, bottom] = [mapped(r.top, "rows", moves), mapped(r.bottom, "rows", moves)];
  const [left, right] = [mapped(r.left, "cols", moves), mapped(r.right, "cols", moves)];
  if (top === null || bottom === null || left === null || right === null) return null;
  return { top, bottom, left, right };
}

/**
 * A fill's place where the save's inserts or deletes moved it, ", on D3:D9 as the file now numbers it", the columns its
 * formula reads (reads-columns.ts), and what its cells show once worked out (fill-shows.ts); a formula a cell line
 * wrote, the columns it reads; else "". One that goes on from the cell above, `carried`, reads what that one does. The
 * saved book names the sheet as `named` does, after a rename the save made.
 */
function fillPlace(
  e: SheetEdit,
  written: readonly SheetEdit[],
  after: WorkbookModel,
  blocks: Blocks,
  named: (sheet: string) => string,
  carried: boolean,
): string {
  if (e.kind === "set" && typeof e.value === "string" && e.value.startsWith("=")) {
    const now = e.under === undefined ? fillNow({ sheet: e.sheet, range: e.at }, written) : null;
    return now === null || carried ? "" : readsText(after, blocks, named(e.sheet), now.top, now.left);
  }
  if (e.kind !== "fill") return "";
  const now = fillNow(e, written);
  if (now === null) return "";
  const at = formatA1(now, null);
  const p = parseA1(e.range);
  const moved = p.ok && at === formatA1(p.range, null) ? "" : `, on ${at} as the file now numbers it`;
  const sheet = named(e.sheet);
  const reads = carried ? "" : readsText(after, blocks, sheet, now.top, now.left);
  return moved + reads + fillShows(after, sheet, now);
}

const lines = (n: number, axis: "rows" | "cols"): string =>
  `${n} ${axis === "rows" ? "row" : "column"}${n === 1 ? "" : "s"}`;

/**
 * Written edits grouped by file and line, so a row line's cells read as one, from the book `before` the save to the
 * saved one, `after`, whose name of each sheet `named` gives; `many`, of a workbook of two sheets or more. A look
 * line's words that `problems` name were not written.
 */
export function writtenLines(
  edits: readonly SheetEdit[],
  { before, after }: { readonly before: WorkbookModel; readonly after: WorkbookModel },
  many: boolean,
  named: (sheet: string) => string,
  problems: readonly Problem[] = [],
): string[] {
  const byLine = new Map<string, string[]>();
  const refused = Map.groupBy(
    problems.filter((p) => p.words !== undefined && p.anew !== true),
    (p) => `${p.file}:${p.line}`,
  );
  const blocks = blocksOnce(after);
  const carried = carriedOnce(edits, after, named);
  const place = (e: SheetEdit): string =>
    fillPlace(e, edits, after, blocks, named, carried(e) !== null) + columnPut({ before, after, edits, named }, e);
  const told = toldOnce(edits, after, named, { carried, reading: place, words: { content, short: shortText } });
  const say = (at: string, words: string): Map<string, string[]> => byLine.set(at, [...(byLine.get(at) ?? []), words]);
  const gone = (e: SheetEdit): boolean => e.kind === "rule" && e.from.after === "";
  const rulesGone = Map.groupBy(edits.filter(gone), (e) => where(e.from));
  for (const e of edits) {
    const key = where(e.from);
    // The line of many rules, removed, says how many went with it, once.
    const went = gone(e) ? (rulesGone.get(key)?.length ?? 0) : 0;
    if (went > EACH) {
      byLine.set(key, [...new Set([...(byLine.get(key) ?? []), `${went} rules removed`])]);
      continue;
    }
    const range = told.get(e);
    if (range !== undefined) {
      if (range.first === e) say(where(range.from), range.text);
      continue;
    }
    const placed = lookPlace(e, edits) + viewPlace(e, after, edits, named) + place(e) + onSheet(e, many, named);
    const not = e.from.gone === true ? [] : (refused.get(`${e.from.file}:${e.from.lines[0]}`) ?? []);
    const by = signerOf(e, edits, after, named) ?? undefined;
    const said = writtenText(e, not.flatMap((p) => p.words ?? []), { above: carried(e), by });
    say(key, said + placed);
  }
  // A line two edits wrote, a new sheet and its view, says its words once.
  const lines = [...byLine].map(([at, xs]) => `- ${at}: ${[...new Set(xs)].join("; ")}`);
  return lines.length <= NAMED
    ? lines
    : [
        ...lines.slice(0, NAMED),
        `- and ${lines.length - NAMED} more lines, as the folder shows them now`,
      ];
}

/**
 * The lines that asked for what the workbook held already, each once: a look widened over a new row, which took the
 * look of the row above it, sets nothing, and the line is read all the same; so does a table's line grown with the
 * rows the save added after it, which grew the table. A range line's cell on a new row is left to that line's words,
 * and the formulas typed on new rows that the insert had filled them with are said together.
 */
export function sameLines(same: readonly SheetEdit[], many = false): string[] {
  const what = (e: SheetEdit): string => {
    if (e.kind === "rule") return "it grew to that range with the rows the save added";
    if (e.kind === "sort") return "the rows are in that order already";
    if (e.kind !== "look") return "the workbook holds that already";
    if (e.target.table !== undefined) return `the table is on ${e.target.range} already`;
    return "its cells have that look already";
  };
  const line = (e: SheetEdit): string =>
    `${where(e.from)}: ${writtenText(e)}${onSheet(e, many)}: no change, ${what(e)}`;
  const filled = (e: SheetEdit): boolean =>
    e.kind === "set" && e.under?.axis === "rows" && typeof e.value === "string" && e.value.startsWith("=");
  const own = same.filter((e) => !(newLine(e) && e.under?.ranged === true));
  return [...new Set([...own.filter((e) => !filled(e)).map(line), ...filledLines(own.filter(filled))])];
}

/** The formulas new rows' lines gave that the rows took with the insert, a line for each run of the file's lines. */
function filledLines(edits: readonly SheetEdit[]): string[] {
  const out: string[] = [];
  for (const [file, all] of Map.groupBy(edits, (e) => e.from.file)) {
    const runs: { lines: number[]; cols: Set<string> }[] = [];
    for (const e of all.toSorted((a, b) => (a.from.lines[0] ?? 0) - (b.from.lines[0] ?? 0))) {
      const [line = 0] = e.from.lines;
      let run = runs.at(-1);
      if (run === undefined || line - (run.lines.at(-1) ?? 0) > 1) runs.push((run = { lines: [], cols: new Set() }));
      run.lines.push(line);
      if (e.kind === "set") run.cols.add(e.at.replace(/[\d$]/gu, ""));
    }
    for (const { lines, cols } of runs) {
      const columns = `${cols.size === 1 ? "column" : "columns"} ${[...cols].join(", ").replace(/, ([^,]*)$/u, " and $1")}`;
      const at = where({ file, lines, before: "", after: "" });
      out.push(`${at}: the formulas in ${columns} are those of the rows beside, which the new rows took with the insert: no change`);
    }
  }
  return out;
}

/**
 * What a refused formula line's cells hold in the saved file where it is one formula, as " C4:C6 keep =MINIFS(…)."; ""
 * where they hold none, or where the save moved its sheet's rows or columns and the line's address names others. The
 * saved book names the sheet as `named` does.
 */
function keptThere(
  e: SheetEdit,
  sent: Sent,
  after: WorkbookModel | undefined,
  named: (sheet: string) => string,
): string {
  const at = e.kind === "fill" ? e.range : e.kind === "set" && e.under === undefined ? e.at : null;
  const p = at === null ? null : parseA1(at);
  const sheet = "sheet" in e ? e.sheet : null;
  const s = after?.sheets.find((x) => sheet !== null && x.name === named(sheet));
  const moved = sent.applied.some((a) =>
    a.edits.some((m) => (m.kind === "insert" || m.kind === "delete") && m.sheet === sheet),
  );
  if (p?.ok !== true || s === undefined || moved) return "";
  const forms = new Set<string>();
  let first: string | null = null;
  for (let row = p.range.top; row <= p.range.bottom; row++)
    for (let col = p.range.left; col <= p.range.right; col++) {
      const f = s.cells.get(row, col)?.formula ?? null;
      forms.add(f?.relative ?? "");
      first ??= f?.stored ?? null;
    }
  if (first === null || forms.size !== 1 || forms.has("")) return "";
  const many = p.range.top !== p.range.bottom || p.range.left !== p.range.right;
  return ` ${at} ${many ? "keep" : "keeps"} =${shownFormula(first)}.`;
}

/**
 * A line no edit was read from, with why. One of a sheet's file that the folder holds no more is quoted whole, and so
 * are the lines under it that the same words are about; of a new row that went in, the cell left out alone.
 */
function problemLines(p: Problem, sent: Sent, folders: Folders | undefined): NotWritten[] {
  const at = (line: number): string => ` line ${line}${p.anew === true ? "" : nowAt(folders, p.file, line)}`;
  const lost = (line: number | null): string | null => (line === null ? null : lostLine(folders, p.file, line));
  const line = lost(p.line);
  const rowIn = sent.applied.some((a) =>
    a.edits.some((e) => e.kind === "insert" && e.from.file === p.file && e.from.lines.includes(p.line ?? 0)),
  );
  const cell = p.whole === true || rowIn;
  const text = cell ? p.text : (line ?? shortText(p.text));
  const rest = !cell || rowIn || line === null || text.includes(line) || line.includes(text) ? "" : ` You wrote: ${line}`;
  const held = !cell && line === null && p.anew !== true;
  const said = (words: string, l: number | null): NotWritten => ({ text: words, file: p.file, line: l, why: p.why, cells: null });
  return [
    said(`- ${p.file}${p.line === null ? "" : at(p.line)}: ${text}: ${p.why}.${rest}`, held ? p.line : null),
    ...(p.also ?? []).flatMap((l) => (lost(l) === null ? [] : [said(`- ${p.file}${at(l)}: ${lost(l)}: the same.`, null)])),
  ];
}

/** The lines of an edit of new rows or columns that the folder holds no more, whole, where the receipt's words cut them. */
function lostText(folders: Folders | undefined, e: SheetEdit): string | null {
  const lost = e.from.lines.flatMap((l) => lostLine(folders, e.from.file, l) ?? []);
  if (lost.length === 0 || (e.kind === "set" && !writtenText(e).includes("…"))) return null;
  return `as you wrote ${lost.length === 1 ? "it" : "them"}: ${lost.join(" and then ")}`;
}

/** The formula an edit writes, and its cells; undefined for any other edit. */
const formulaTyped = (e: SheetEdit): { formula: string; at: string } | undefined =>
  e.kind === "fill"
    ? { formula: e.formula, at: e.range }
    : e.kind === "set" && typeof e.value === "string" && e.value.startsWith("=")
      ? { formula: e.value, at: e.at }
      : undefined;

/**
 * Each line not written with its whole reason, and what its cells keep. A refused line of a file the save laid out
 * anew without it is quoted whole (lines-now.ts); a problem's text is its line already.
 */
export function notWritten(
  problems: readonly Problem[],
  sent: Sent,
  folders?: Folders,
  many = false,
  after?: WorkbookModel,
  named: (sheet: string) => string = (s) => s,
): NotWritten[] {
  const seen = new Set<string>();
  const out: NotWritten[] = [];
  for (const p of problems) out.push(...problemLines(p, sent, folders));
  for (const r of sent.refused) {
    const f = r.edit.from;
    const [first] = f.lines;
    const gone =
      folders === undefined || first === undefined || f.lines.length > 1 || f.gone === true
        ? null
        : goneLine(folders, f.file, first);
    const said =
      gone === null
        ? (lookLine(folders, r.edit, many) ?? `: ${lostText(folders, r.edit) ?? writtenText(r.edit)}${onSheet(r.edit, many)}`)
        : ` ${gone}`;
    const why = whyNot(r.reason, formulaTyped(r.edit));
    const kept = keptThere(r.edit, sent, after, named);
    const text = `- ${where(f)}${said}: not written, since ${why}.${kept}`;
    // The sheet's file holds the line still, so that the receipt may count it with others of its reason.
    const held = f.lines.length === 1 && f.gone !== true && kept === "";
    const line = held && first !== undefined && lostLine(folders, f.file, first) === null ? first : null;
    const cells = r.edit.kind === "set" && r.edit.under === undefined ? r.edit.at : null;
    if (!seen.has(text)) out.push({ text, file: f.file, line, why: likeWhy(r.reason, why), cells });
    seen.add(text);
  }
  return out;
}
