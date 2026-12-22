// What a workbook save did beyond the lines it wrote, in the folder's words: what an insert or a delete moved with
// it, every cell that now shows an error, values left for Excel, widths and heights the tools set, notes the engine
// adds to a write (a value off a cell's list, a table column to name), charts redrawn, and the cells whose values the
// reader's region decides.
import type { SheetApplied } from "@agentic-office/contracts";
import { cutOff, takes, validationAt, valueOf } from "../../core/regions/index.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, columnNumber, formatA1, parseA1 } from "@agentic-office/types";
import { besideLine } from "./beside-line.ts";
import { departedLines, type Asked } from "./departs.ts";
import { heightLines } from "./heights.ts";
import { paperLine, printLine, type Looked, type Print } from "./print-line.ts";
import { cellsOf, EACH } from "./rule-groups.ts";
import { undoneLine } from "./split-merges.ts";

type Note = SheetApplied["notes"][number];

const counted = (n: number, one: string, many: string): string[] =>
  n === 0 ? [] : [`${n} ${n === 1 ? one : many}`];

const BETWEEN =
  /^((?:'(?:[^']|'')*'|[^'\s!]+)![A-Z]+\d+(?::[A-Z]+\d+)?) (?:takes|take|left empty)\b/u;

/**
 * Whether an insert's fact on its new cells between two formulas ("Sheet1!E5 takes the formula of E4 and E6") still
 * holds: a later call of the save that wrote one of them, as a new row's line does, has the last word.
 */
function standing(fact: string, call: number, wrote: ReadonlyMap<string, number>): boolean {
  const m = BETWEEN.exec(fact);
  const p = m === null ? null : parseA1(m[1] ?? "");
  if (p?.ok !== true) return true;
  for (let row = p.range.top; row <= p.range.bottom; row++) {
    const at = formatA1({ ...p.range, top: row, bottom: row }, p.sheet ?? null);
    if ((wrote.get(at) ?? -1) > call) return false;
  }
  return true;
}

const NO_TOTAL = /^(rows? .* in no total: )(.*)$/u;

/**
 * An insert's fact that its rows are in no total, with each total a later call of the save wrote left out, as a line
 * that counts the new rows does; null once none is left. `what` is the insert, its sheet first.
 */
function totalsLeft(fact: string, what: string, call: number, wrote: ReadonlyMap<string, number>): string | null {
  const m = NO_TOTAL.exec(fact);
  if (m === null) return fact;
  const left = (m[2] ?? "").split(/; (?=(?:\S+|'.*')?[A-Z]+\d+ totals |and \d+ more)/u).filter((said) => {
    const at = said.slice(0, said.indexOf(" totals "));
    return ![...wrote].some(
      ([cell, k]) => k > call && (cell === at || (cell.endsWith(`!${at}`) && what.startsWith(`${cell.slice(0, -at.length - 1)} `))),
    );
  });
  return left.length === 0 ? null : `${m[1] ?? ""}${left.join("; ")}`;
}

function structureLines(a: SheetApplied, call: number, wrote: ReadonlyMap<string, number>): string[] {
  return a.structure.map((s) => {
    const r = s.rewritten;
    const moved = [
      ...counted(r.formulas, "formula", "formulas"),
      ...counted(r.names, "name", "names"),
      ...counted(r.tables, "table", "tables"),
      ...counted(
        r.ranges,
        "range of formats, lists or filters",
        "ranges of formats, lists and filters",
      ),
      ...counted(r.keptParts, "chart or other part", "charts and other parts"),
    ];
    const widened = s.widened.map((w) => `${w.at} to ${w.to}`);
    return [
      `${s.what}: ${s.moved}`,
      ...(moved.length === 0 ? [] : [`moved with it: ${moved.join(", ")}`]),
      ...(widened.length === 0
        ? []
        : [
            `grown to take the rows: ${widened.slice(0, 8).join(", ")}${widened.length > 8 ? ` and ${widened.length - 8} more` : ""}`,
          ]),
      ...(s.removed.length === 0 ? [] : [`gone with it: ${s.removed.join(", ")}`]),
      // The sheet session says "classes" for the looks a new row copies; the folder says looks.
      ...s.facts
        .filter((f) => standing(f, call, wrote))
        .flatMap((f) => totalsLeft(f, s.what, call, wrote) ?? [])
        .map((f) => f.replace(/^classes from/u, "looks from")),
    ].join("; ");
  });
}

/**
 * The formulas either side of a typed value: "of one pattern" only when they match once moved to one cell; the engine
 * calls them one pattern when only their numbers differ (WORKDAY(GoLive,-3,…) and WORKDAY(GoLive,-1,…)), and then
 * both are named, so the reader sees the step between them.
 */
function besideText(
  n: Extract<Note, { note: "typed_among_formulas" }>,
  after: WorkbookModel,
): string {
  if (n.beside === null) return "";
  const p = parseA1(n.at);
  const sheet = p.ok ? after.sheets.find((s) => s.name === (p.sheet ?? s.name)) : undefined;
  const [a, z] = n.beside.cells.split(" and ").map((x) => {
    const q = parseA1(x);
    return q.ok ? sheet?.cells.get(q.range.top, q.range.left) : undefined;
  });
  const [fa, fz] = [a?.formula, z?.formula];
  if (fa == null || fz == null || fa.relative === fz.relative)
    return `, between ${n.beside.cells}, formulas of one pattern (the first holds ${n.beside.formula})`;
  return `, between ${n.beside.cells}, formulas alike but for their numbers (=${fa.stored} and =${fz.stored})`;
}

function ruleLine(n: Extract<Note, { note: "rule_extended" }>): string {
  if (n.what === "filter") return `the filter buttons on ${n.from} now cover ${n.to}`;
  const what = n.what === "conditional" ? "conditional format" : "drop-down list";
  if (n.from === "") return `a new ${what} covers ${n.to}`;
  return n.to === ""
    ? `the ${what} of ${n.from} is removed`
    : `the ${what} of ${n.from} now covers ${n.to}${testText(n)}`;
}

const ruleGone = (n: Note): n is Extract<Note, { note: "rule_extended" }> =>
  n.note === "rule_extended" && n.to === "";

/** The rules a save took out, where they are too many for a line each; else null. */
function rulesGone(notes: readonly Note[]): string | null {
  const gone = notes.filter(ruleGone);
  if (gone.length <= EACH) return null;
  return `${gone.length} rules are removed, of ${cellsOf(gone.map((n) => n.from))}`;
}

/** ", each cell tested by its own cells as before: its line reads `when A2>0`, …" for a test moved with its ranges; else "". */
function testText(n: Extract<Note, { note: "rule_extended" }>): string {
  const p = parseA1(n.to.split(" ")[0] ?? "");
  if (n.test === undefined || !p.ok) return "";
  const at = `${columnLetters(p.range.left)}${p.range.top}`;
  return `, each cell tested by its own cells as before: its line reads \`when ${n.test}\`, the test of ${at}`;
}

/**
 * Whether a cell a call found off its list is off it in the saved workbook too: a list given that choice, or a cell
 * its range reads written, in the same save is checked against the list as the save leaves it.
 */
function stillOff(n: Extract<Note, { note: "outside_validation" }>, after: WorkbookModel): boolean {
  const p = parseA1(n.at);
  const sheet = p.ok ? after.sheets.find((s) => s.name === p.sheet) : undefined;
  if (!p.ok || sheet === undefined) return true;
  const [row, col] = [p.range.top, p.range.left];
  const v = validationAt(sheet, row, col);
  const c = sheet.cells.get(row, col);
  const value = c === undefined ? null : valueOf(c);
  if (v === null || value === null || value.kind === "error") return true;
  return takes(after, sheet, v, value) !== true;
}

function offLine(
  n: Extract<Note, { note: "outside_validation" }>,
  after: WorkbookModel,
): string | null {
  if (n.cells === 1 && !stillOff(n, after)) return null;
  const more = n.cells > 1 ? `, and ${n.cells - 1} more cells` : "";
  return `${n.at} took ${n.sent}, which is not one of its list's choices (${n.rule}${more}): write one of them`;
}

function noteLine(n: Note, after: WorkbookModel): string | null {
  switch (n.note) {
    case "outside_validation":
      return offLine(n, after);
    case "table_reference":
      return `${n.at} reads ${n.range}, all of a table's rows: name it ${n.use}, so a row added to the table counts`;
    case "rule_extended":
      // A list given other choices on its own cells says so on its line's receipt line, and a new colour rule has a
      // line of its own (rules-made.ts).
      return n.from === n.to || (n.from === "" && n.what === "conditional") ? null : ruleLine(n);
    case "number_from_text":
      return `${n.at} took "${n.from}" as the number ${n.to}`;
    case "format_typed":
    case "merge_undone":
      // Said once for the save (typedLines, undoneLine).
      return null;
    case "look_beside":
      return besideLine(n, after);
    case "merged_anchor":
      return `${n.from} is under the merged cells ${n.merge}, which show only what ${n.to} holds: written there`;
    case "range_not_widened":
      return `${n.range} was not grown to take the new rows: check it`;
    case "text_cut":
      return `${n.at} shows about ${n.shows} of its ${n.of} characters in ${n.within}, the rest cut off: widen its column in format.md, or wrap it`;
    case "typed_among_formulas": {
      const who = n.cells === 1 ? `${n.at} holds` : `${n.at} and ${n.cells - 1} more cells hold`;
      const held = n.held === null ? "" : ` in place of ${n.held}`;
      return `${who} a typed value${held}${besideText(n, after)}`;
    }
    case "address_moved":
    case "address_normalized":
    case "calc_chain_removed":
    case "field_alias":
    case "function_case":
    case "sheet_defaulted":
    case "sheet_quoted":
      // The folder sends addresses as laid out and the save maps them: these say nothing a reader acts on.
      return null;
  }
}

/** Whether a cell that took the format it was typed in holds it in the saved workbook: a later format line stands. */
function stillTyped(n: Extract<Note, { note: "format_typed" }>, after: WorkbookModel): boolean {
  const p = parseA1(n.at);
  const sheet = p.ok ? after.sheets.find((s) => s.name === p.sheet) : undefined;
  if (!p.ok || sheet === undefined) return true;
  const c = sheet.cells.get(p.range.top, p.range.left);
  return c !== undefined && after.styles.xf(c.xf)?.code === n.format;
}

/**
 * The cells that took the number format their numbers were typed in and hold it after the save, one line a format,
 * four cells named at most.
 */
function typedLines(notes: readonly Note[], after: WorkbookModel): string[] {
  const by = new Map<string, string[]>();
  for (const n of notes)
    if (n.note === "format_typed" && stillTyped(n, after))
      by.set(n.format, [...(by.get(n.format) ?? []), n.at]);
  return [...by].map(([format, ats]) => {
    const named =
      ats.length <= 4
        ? ats.join(", ").replace(/, ([^,]*)$/u, " and $1")
        : `${ats.slice(0, 4).join(", ")} and ${ats.length - 4} more cells`;
    const one = ats.length === 1;
    return `${named} ${one ? "takes" : "take"} the number format ${format}, as typed, where ${one ? "it" : "each"} had none`;
  });
}

type Fact = SheetApplied["layout"][number];

/** A widening that a later call of the save replaced, as a `widths` line does, is no longer true: the last word stands. */
function stillWidened(f: Extract<Fact, { fact: "width" }>, after: WorkbookModel): boolean {
  const sheet = after.sheets.find((s) => s.name === f.sheet);
  const now =
    sheet?.cols.get(columnNumber(f.cols.split(":")[0] ?? ""))?.size ?? sheet?.defaultWidth;
  return now !== undefined && Math.abs(now - f.to) < 0.01;
}

/** Whether a text a call found cut off is still cut off in the saved workbook. */
function stillCut(n: Extract<Note, { note: "text_cut" }>, after: WorkbookModel): boolean {
  const p = parseA1(n.at);
  const sheet = p.ok ? after.sheets.find((s) => s.name === p.sheet) : undefined;
  const c = p.ok ? sheet?.cells.get(p.range.top, p.range.left) : undefined;
  return sheet === undefined || c === undefined || cutOff(after, sheet, c);
}

/**
 * What a call set so its sheet reads whole, as widenings, and how each sheet prints, by sheet. The rows it made taller
 * go in `heights`, each row's last height by its sheet, for the receipt to sum up.
 */
function layoutLines(
  a: SheetApplied,
  after: WorkbookModel,
  printing: Map<string, string>,
  heights: Map<string, Map<number, number>>,
  looks: Looked,
): { readable: string[]; other: string[] } {
  const readable: string[] = [];
  const other: string[] = [];
  for (const f of a.layout) {
    // A fit line asked for its width: what it came to, widened or narrowed, goes with the save's other words.
    if (f.fact === "width" && f.why === "fit" && stillWidened(f, after))
      other.push(
        `${f.sheet} column ${f.cols} fitted to its cells: ${f.to > f.from ? "widened" : "narrowed"} from ${f.from} to ${f.to}`,
      );
    if (f.fact === "width" && f.why !== "set" && f.why !== "fit" && stillWidened(f, after))
      readable.push(
        `${f.sheet} column ${f.cols} widened from ${f.from} to ${f.to}, so ${f.why === "text" ? "its text shows whole" : "its values show, not ###"}`,
      );
    if (f.fact === "height") {
      const rows = heights.get(f.sheet) ?? new Map<number, number>();
      for (const r of f.rows) rows.set(r, f.to);
      heights.set(f.sheet, rows);
    }
    if (f.fact === "table") other.push(`${f.sheet}!${f.range} is now the table ${f.name}`);
    // A later call of the save prints the sheet again: its set-up is the save's last word, and its pages are those of
    // the saved workbook, as a later call can still write rows the call that set the printing found empty or missing.
    if (f.fact === "print") printing.set(f.sheet, printLine(f, after, looks));
  }
  return { readable, other };
}

type Regional = NonNullable<Extract<SheetApplied["recalc"], { ran: true }>["regional"]>[number];
const REGION: Readonly<Record<Regional["region"], string>> = {
  day_first:
    "a date in numbers, whose day and month a region that writes the day first reads swapped",
  currency: "a sum in a currency other than $ and €, which only a region of that currency reads",
  decimal_comma:
    "a number with a decimal comma, which only a region that writes one reads as that number",
};

/** One line for the save: the cells whose values the reader's region decides, and why the first does. */
function regionLine(cells: readonly Regional[]): string | null {
  const first = cells[0];
  if (first === undefined) return null;
  const ats = cells.map((c) => c.at);
  const named =
    ats.length <= 4
      ? ats.join(", ").replace(/, ([^,]*)$/u, " and $1")
      : `${ats.slice(0, 4).join(", ")} and ${ats.length - 4} more cells`;
  const one = cells.length === 1;
  return `${named} ${one ? "reads" : "read"} "${first.text}", ${REGION[first.region]}: ${one ? "its value depends" : "their values depend"} on the reader's region, and ao shows what a US English Excel shows`;
}

export interface Facts {
  readonly moved: string[];
  readonly errors: string[];
  /** Widths and heights the save set so the sheet reads whole. */
  readonly readable: string[];
  /** How each sheet a call printed prints after the save. */
  readonly printing: string[];
  readonly other: string[];
  /** Why the engine left a formula cell with no value, by its address: the function or format it does not compute. */
  readonly why: ReadonlyMap<string, string>;
  /** Those of `why` left with no value only because they read a cell that has none. */
  readonly follows: ReadonlySet<string>;
  /** Why a call's formulas were not worked out, when they were not. */
  readonly notRun: string[];
}

/**
 * What every applied call did besides its lines, each list in its order. Widths, cut text and pages are as the saved
 * workbook `after` holds them; a later call's word on a cell or a sheet stands. `looked`: the cells the save's look
 * lines gave their looks and its range lines their formulas (new-looks.ts lookedCells), and those whose look it kept.
 */
export function factsAfter(
  applied: readonly SheetApplied[],
  after: WorkbookModel,
  looked: Asked,
): Facts {
  const out = { moved: [] as string[], errors: [] as string[], other: [] as string[] };
  const readable: string[] = [];
  const printing = new Map<string, string>();
  const heights = new Map<string, Map<number, number>>();
  const why = new Map<string, string>();
  const follows = new Set<string>();
  const notRun: string[] = [];
  const regional = new Map<string, Regional>();
  // Each cell's last writer among the calls, by its address.
  const wrote = new Map(applied.flatMap((a, k) => a.cells.map((c) => [c.at, k] as const)));
  const manyGone = rulesGone(applied.flatMap((a) => a.notes));
  if (manyGone !== null) out.other.push(manyGone);
  for (const [k, a] of applied.entries()) {
    out.moved.push(...structureLines(a, k, wrote));
    const r = a.recalc;
    if (!r.ran) notRun.push(r.detail);
    else {
      out.errors.push(
        ...r.newErrors.map(
          (e) => `${e.at} ${e.error} ${e.formula}${e.cause === null ? "" : ` (${e.cause})`}`,
        ),
      );
      for (const x of r.notComputed) {
        const at = x.at.replaceAll("$", "");
        why.set(at, x.detail);
        if (x.why === "depends_on_not_computed") follows.add(at);
        else follows.delete(at);
      }
      for (const x of r.regional ?? []) regional.set(x.at, x);
    }
    const laid = layoutLines(a, after, printing, heights, looked.looks);
    readable.push(...laid.readable);
    // Text cut off by the next cell is under "Cut off in print now:" (cut.ts); a merge's own clip stays here.
    out.other.push(
      ...a.notes.flatMap((n) =>
        (manyGone !== null && ruleGone(n)) ||
        (n.note === "text_cut" && (!stillCut(n, after) || !n.within.includes(":")))
          ? []
          : (noteLine(n, after) ?? []),
      ),
      ...laid.other,
    );
  }
  out.other.push(
    ...departedLines(
      after,
      applied.flatMap((a) => a.departures.added),
      looked,
    ),
  );
  out.other.push(...undoneLine(applied.flatMap((a) => a.notes)));
  out.other.push(...typedLines(applied.flatMap((a) => a.notes), after));
  for (const [sheet, rows] of heights) readable.push(...heightLines(sheet, rows));
  const region = regionLine([...regional.values()]);
  if (region !== null) out.other.push(region);
  const once = (xs: readonly string[]): string[] => [...new Set(xs)];
  const prints = applied.flatMap((a) => a.layout.filter((f): f is Print => f.fact === "print"));
  const paper = paperLine(prints, after);
  return {
    moved: out.moved,
    errors: once(out.errors),
    readable: once(readable),
    printing: [...printing.values(), ...(paper === null ? [] : [paper])],
    other: once(out.other),
    why,
    follows,
    notRun: once(notRun),
  };
}
