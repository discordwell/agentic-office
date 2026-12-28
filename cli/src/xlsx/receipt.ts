// A workbook save's receipt: each line written, in the folder's words; each line not written with its whole
// reason; each look line whose cells do not hold its look in the saved file (looks-held.ts); every cell that now
// shows an error, and each that showed nothing and now shows a value in a gap a fill wrote (appeared.ts), or that
// shows one past the last row with data (nothing-read.ts); each result other than its line gives, or a 0 (came-out.ts); each row
// it wrote that leaves empty a cell the rest of its table fills (unfilled.ts); each date it wrote that the workbook
// gave nowhere (dates-said.ts); what an insert or a delete moved; text and numbers that print cut off now and did
// not before; how its sheets print (pages-said.ts); and what else the save did, each under its own heading. Short
// for a small edit.
import { plural } from "@agentic-office/contracts/view";
import { narrowColumns } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import {
  appeared,
  bracketsSaid,
  cameOut,
  chartTextsNew,
  cutLine,
  cutWritten,
  errorsNow,
  factsAfter,
  faintLines,
  goneBeside,
  hashLine,
  standInSaid,
  hashRows,
  mergeCutsNew,
  mergeLine,
  lookedCells,
  looksKept,
  looksNotHeld,
  noFormatSaid,
  nothingRead,
  nowNamed,
  saidAgain,
  offListLines,
  newColumns,
  leftHeadingsSaid,
  touchingSaid,
  typedSaid,
  leftOutLine,
  rowsLeftOut,
  unfilledLines,
  unvalued,
  valuesChanged,
  wordsOfClass,
  type Facts,
  type Problem,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import { columnLetters, parseA1, type XfIndex } from "@agentic-office/types";
import type { NewName } from "@agentic-office/service/ao";
import { UNSOURCED, type Placed } from "../dates-said.ts";
import { wrongDayLine } from "@agentic-office/service/ao/found";
import { chartsCut } from "./charts-cut.ts";
import { chartCellsRead, chartLooks, chartsCrowded, chartsPastValues } from "./charts-looks.ts";
import { chartsOver, chartTextsLine } from "./charts-over.ts";
import { bookTexts, unsourcedLines, writtenWords } from "./dates.ts";
import { frozenTall } from "./frozen-tall.ts";
import { type Sent, sheetPath } from "@agentic-office/service/folder/xlsx";
import type { Folders } from "./lines-now.ts";
import { notWritten, sameLines, writtenLines } from "./lines-written.ts";
import { opensSaid } from "./opens-said.ts";
import { pagesChanged } from "./pages-said.ts";
import { refusedOnce } from "./refused-once.ts";
import { unwrittenReads } from "./unwritten-reads.ts";

/**
 * Columns that print cut off or as ### now and did not before the save: ### and text the save wrote by their cells and
 * the width that shows them, other text counted. The edits name each sheet as laid out; `named` gives its name now, which
 * a rename in the same save changed. Merged cells too narrow for their title or number are named with them.
 */
function cutNow(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
  named: (sheet: string) => string,
): string[] {
  const was = (s: SheetModel): Map<number, { cells: number; cut: number }> => {
    const b = before.sheets.find((x) => x.key === s.key);
    return new Map(b === undefined ? [] : narrowColumns(before, b).map((n) => [n.col, n] as const));
  };
  const written = cutWritten(
    after,
    edits.map((e) => ("sheet" in e ? { ...e, sheet: named(e.sheet) } : e)),
  );
  const standIns = new Set(written.flatMap((w) => (w.standIn === null ? [] : [standInSaid(w.standIn)])));
  const counted = after.sheets.flatMap((s) => {
    if (s.kind !== "worksheet") return [];
    const old = was(s);
    return narrowColumns(after, s).flatMap((n) => {
      if (n.standIn !== null && n.cut > (old.get(n.col)?.cut ?? 0)) standIns.add(standInSaid(n.standIn));
      const mine = written.filter((w) => w.sheet === s && w.col === n.col).reduce((k, w) => k + w.rows.length, 0);
      const [hashes, cut] = [
        n.cells - (old.get(n.col)?.cells ?? 0),
        n.cut - (old.get(n.col)?.cut ?? 0) - mine,
      ];
      const b = before.sheets.find((x) => x.key === s.key);
      const hashed = b === undefined || hashes <= 0 ? [] : hashRows(before, b, n.col);
      return [
        ...(hashes > 0 ? [hashLine(after, s, n.col, hashed)] : []),
        ...(cut > 0
          ? [
              `${s.name} column ${columnLetters(n.col)}: ${cut} more texts are cut off by the next cell: widen it in format.md, or wrap the text`,
            ]
          : []),
      ];
    });
  });
  const merged = mergeCutsNew(before, after);
  for (const x of merged) if (x.standIn !== null) standIns.add(standInSaid(x.standIn));
  return [...counted, ...written.map(cutLine), ...merged.map((x) => mergeLine(after, x)), ...standIns];
}

/** The tools' style class names, "S6", said as format.md's look words. */
function inLooks(text: string, model: WorkbookModel): string {
  const base = model.styles.classOf(0 as XfIndex);
  return text.replace(/\bis (S\d+)\b/gu, (whole, id: string) => {
    const c = model.styles.classes.find((x) => String(x.id) === id);
    if (c === undefined) return whole;
    const words = wordsOfClass(c, base);
    return `has the look ${words.length === 0 ? "of a plain cell" : words.join(" · ")}`;
  });
}

export interface ReceiptInput {
  readonly name: string;
  readonly problems: readonly Problem[];
  /** What the save did other than the lines say: a typed number's digits kept. */
  readonly notes: readonly string[];
  /** What a sheet the save copied still says of the first (copies-said.ts). */
  readonly copies?: readonly string[];
  /** What each sort line did, the save's last step (sorts-last.ts). */
  readonly sorted?: readonly string[];
  readonly sent: Sent;
  readonly before: WorkbookModel;
  readonly after: WorkbookModel;
  /** Of dates the workbook gives nowhere, those no other file of the session gives (dates-given.ts). */
  readonly beside?: (found: readonly Placed[]) => readonly Placed[];
  /** The agent's files and the folder the save left, to place each line not written. */
  readonly folders?: Folders;
  /** The things the work gave a new name their drop-downs do not offer yet, which another line of the save's answer names. */
  readonly names?: readonly NewName[];
  /** The workbook as the session first laid it out, where kept: a chart it lacks was drawn here. */
  readonly began?: () => WorkbookModel | null;
}

/** Areas named one by one in the line of cells with no value; past this many the rest are counted. */
const AREAS = 12;

/** Reasons named one by one in that line; past this many the rest of the cells are counted. */
const REASONS = 6;

const some = (ats: readonly string[]): string =>
  `${ats.slice(0, 4).join(", ")}${ats.length > 4 ? ` and ${ats.length - 4} more` : ""}`;

/** The words for a formula that names a table or a column the workbook lacks (core/calc/features.ts), and the table. */
const LACKED = /: the workbook has no table (.+) yet$|: the table .+ has no column .+ yet$/u;

/** Why cells hold no value, and who gives them one: Excel when it opens the file, or the line that makes their table. */
function noValue(reason: string): string {
  const lacked = LACKED.exec(reason);
  if (lacked === null) return `left for Excel to work out when it opens the file: ${reason}`;
  const makes = lacked[1] === undefined ? "" : `: \`table ${lacked[1]}\` on the look line of its range in format.md makes it`;
  return `no value in ${reason}${makes}`;
}

/**
 * The cells of `facts.why` that still hold no value after the save, with why, grouped by reason: "A19: it uses …".
 * The cells that only read one of those are one group, however many cells they read, unless all read the same one.
 */
function reasons(facts: Pick<Facts, "why" | "follows">, after: WorkbookModel): string[] {
  const own = new Map<string, string[]>();
  const reads = new Map<string, string[]>();
  for (const [at, detail] of facts.why) {
    const p = parseA1(at);
    const sheet = p.ok ? after.sheets.find((s) => s.name === (p.sheet ?? s.name)) : undefined;
    const c = p.ok ? sheet?.cells.get(p.range.top, p.range.left) : undefined;
    if (c === undefined || c.formula === null || c.cached !== null) continue;
    const by = facts.follows.has(at) ? reads : own;
    const ats = by.get(detail);
    if (ats === undefined) by.set(detail, [at]);
    else ats.push(at);
  }
  const first = [...own].slice(0, REASONS).map(([detail, ats]) => `${some(ats)}: ${detail}`);
  const rest = [...own].slice(REASONS).reduce((n, [, ats]) => n + ats.length, 0);
  const others = rest > 0 ? [`${plural(rest, "more cell")} for other reasons`] : [];
  const reading =
    reads.size <= 1
      ? [...reads].map(([detail, ats]) => `${some(ats)}: ${detail}`)
      : [`${some([...reads.values()].flat())}: each reads a cell that is not computed here`];
  return [...first, ...others, ...reading];
}

/**
 * Every formula cell the saved file holds no value for, when the save left more of them than the file had or did
 * not work some out, with why: a viewer that does not recalculate shows them empty. null when the save left none.
 */
function noValueLine(x: ReceiptInput, facts: Facts): string | null {
  const now = unvalued(x.after);
  const notRun = facts.notRun;
  if (now.count === 0 || (notRun.length === 0 && now.count <= unvalued(x.before).count))
    return null;
  const areas =
    now.areas.length <= AREAS
      ? now.areas.join(", ")
      : `${now.areas.slice(0, AREAS).join(", ")} and ${now.areas.length - AREAS} more areas`;
  const why = reasons(facts, x.after);
  const because =
    notRun.length > 0
      ? ` (the engine did not finish: ${notRun.join("; ")})`
      : why.length > 0
        ? ` (${why.join("; ")})`
        : "";
  const others = notRun.length === 0 && now.of > now.count ? ` Every other formula ${REACHED} ${WORKED_OUT}.` : "";
  return `${now.count} formula ${now.count === 1 ? "cell holds" : "cells hold"} no stored value now: ${areas}${because}. Excel works them out when it opens the file; a viewer that does not recalculate shows them empty.${others}`;
}

/** The formulas a save works out: a value that stood stale in the file, which nothing of the save reaches, stays. */
const REACHED = "this save wrote or changed";
const WORKED_OUT = "is worked out, its value stored in the file";

/**
 * That the formulas are worked out and their values in the file, after a save that wrote a formula or a value one reads
 * (`changed`), and the cells an earlier save or another program left without; so nobody is told to recalculate it.
 */
function storedLine(x: ReceiptInput, written: readonly SheetEdit[], facts: Facts, changed: boolean): string | null {
  const formula = (e: SheetEdit): boolean =>
    e.kind === "fill" || (e.kind === "set" && typeof e.value === "string" && e.value.startsWith("="));
  if (facts.notRun.length > 0 || !(changed || written.some(formula))) return null;
  const { count, of, areas } = unvalued(x.after);
  if (of === count) return null;
  const lacking = [...facts.why.values()].filter((why) => LACKED.test(`: ${why}`)).length;
  const how =
    lacking >= count
      ? `${count === 1 ? "holds" : "hold"} none yet`
      : `${count === 1 ? "is" : "are"} left for Excel to work out when it opens the file`;
  const left = count === 0 ? "" : `; ${some(areas)} ${how}, as before`;
  return `Every formula ${REACHED} ${WORKED_OUT}${left}.`;
}

/** A heading and its lines, or nothing when it has none: every line under a heading is of that heading. */
const section = (heading: string, lines: readonly string[]): string[] =>
  lines.length === 0 ? [] : [heading, ...lines.map((l) => `- ${l}`)];

/**
 * The save's notes but those on a line it did not write, or wrote in another way: they say what the line's cells were
 * saved as, and a run of new rows whose cells went after their rows has its own (apart.ts).
 */
function notesKept(x: ReceiptInput): string[] {
  const lines = [...x.sent.refused.map((r) => r.edit), ...x.sent.applied.flatMap((a) => a.apart ?? [])].flatMap((e) =>
    e.from.lines.map((n) => `${e.from.file} line ${n}, `),
  );
  return x.notes.filter((n) => !lines.some((l) => n.startsWith(l)));
}

/** What the save did besides the lines it wrote, each under its own heading. */
function sections(x: ReceiptInput, facts: Facts, none: string | null, values: string | null): string[] {
  const edits = x.sent.applied.flatMap((a) => a.edits);
  const left = none === null ? reasons(facts, x.after) : [];
  return [
    ...section(
      "Cut off in print now:",
      cutNow(x.before, x.after, edits, nowNamed(x.before, x.after)),
    ),
    ...section("Set by the save so the sheet reads whole, part of its look:", facts.readable),
    ...section("Other formula cells worked out again:", values === null ? [] : [values]),
    ...section("How it prints now:", [
      ...facts.printing,
      ...pagesChanged(x, facts.printing),
      ...chartsCut(x.sent, x.before, x.after),
    ]),
    ...section(
      "Also:",
      [
        ...notesKept(x),
        ...sameLines(x.sent.same, manySheets(x)),
        ...frozenTall(edits, x.after),
        ...opensSaid(x.before, x.after, edits),
        ...x.sent.said,
        ...chartLooks(x.sent),
        ...chartCellsRead(x.sent),
        ...chartsCrowded(x.sent),
        ...chartsPastValues(x.sent, x.after),
        ...newColumns({ before: x.before, after: x.after, edits, named: nowNamed(x.before, x.after) }),
        ...bracketsSaid(x.before, edits),
        ...noFormatSaid(x.before, x.after),
        ...touchingSaid(x.before, x.after, edits),
        ...leftHeadingsSaid(x.before, x.after, edits),
        ...offListLines(x.after, edits, nowNamed(x.before, x.after)),
        ...typedSaid(x.after, edits, nowNamed(x.before, x.after)),
        ...facts.other,
        ...left.map(noValue),
      ].map((o) => inLooks(o, x.after)),
    ),
  ];
}

/** The workbook has two sheets or more, before the save or after it: its format.md lines are named with their sheet. */
const manySheets = (x: ReceiptInput): boolean =>
  Math.max(x.before.sheets.length, x.after.sheets.length) > 1;

/** What formulas came to where that is not what their lines give, or 0 (came-out.ts). */
function resultsToCheck(x: ReceiptInput, written: readonly SheetEdit[], named: (s: string) => string): string[] {
  const sheets = x.before.sheets.map((s) => s.name);
  return cameOut(x.after, sheets, written, named, (sheet) => {
    const path = sheetPath(sheet);
    const wrote = x.folders?.wrote.get(path) ?? x.folders?.wrote.get(sheetPath(named(sheet)));
    return { text: wrote ?? "", base: x.folders?.laid(path) };
  });
}

/** A workbook's save draws nothing, so a reply that calls its pages checked rests on a look after it. */
const UNDRAWN = "Its pages are not drawn.";

export function xlsxReceipt(x: ReceiptInput): string {
  // Each line once: a fill or a look over more cells than a call takes is sent in bands that share its edit.
  const written = [...new Set(x.sent.applied.flatMap((a) => a.edits))];
  const many = manySheets(x);
  const refused = notWritten(x.problems, x.sent, x.folders, many, x.after, nowNamed(x.before, x.after));
  const named = nowNamed(x.before, x.after);
  const results = resultsToCheck(x, written, named);
  // A save that wrote nothing left the file as it was: there is nothing to compare, but what its lines kept.
  if (written.length === 0)
    return [
      refused.length > 0
        ? `Not saved: ${x.name} is as it was; no line ${x.problems.some((p) => p.waits === true) ? "was" : "could be"} written.`
        : results.length > 0
          ? `Nothing written: ${x.name} is as it was.`
          : `Nothing written: every changed line asks for what ${x.name} holds already.`,
      ...(refused.length === 0 ? [] : ["Not written, to fix:", ...refusedOnce(refused)]),
      ...section("Results to check:", results),
      ...section("Also:", notesKept(x)),
    ].join("\n");
  const facts = factsAfter(
    x.sent.applied.map((a) => a.result),
    x.after,
    { ...lookedCells(written, named), kept: looksKept(x.before, x.after, written, named) },
    x.names,
  );
  const errors = errorsNow(facts.errors, x.after);
  const shows = appeared(x.before, x.after, written);
  const none = noValueLine(x, facts);
  const values = valuesChanged(x.before, x.after, x.sent.applied.flatMap((a) => a.edits));
  const stored = none === null ? storedLine(x, written, facts, values !== null) : null;
  const rest = [
    ...section("Sheets copied:", [...facts.copied, ...(x.copies ?? [])]),
    ...section("Moved with the rows and columns:", [...facts.moved, ...goneBeside(x.before, x.after, written, named)]),
    ...section("Rows sorted, once every other line was written:", x.sorted ?? []),
    ...(refused.length === 0
      ? []
      : ["Not written, to fix:", ...refusedOnce(refused), ...unwrittenReads(x.sent, x.after).map((l) => `- ${l}`)]),
    ...section(
      "Written, and not what the saved file shows:",
      looksNotHeld(x.after, [...written, ...x.sent.same], named),
    ),
    ...(errors.length === 0 ? [] : [`Cells that now show an error: ${errors.join("; ")}.`]),
    ...(shows === "" ? [] : [`Cells that showed nothing and now show a value: ${shows}.`]),
    ...section("Formulas past the last row with data:", nothingRead(x.after, written, named)),
    ...section("Results to check:", results),
    ...section("Much like what the table holds already, each to check:", saidAgain(x.after, written, named)),
    ...section("Left empty in a row this save wrote:", unfilledLines(x.after, written)),
    ...section("New rows a formula leaves out:", rowsLeftOut(x.before, x.after, written, named).map(leftOutLine)),
    ...section(UNSOURCED, unsourcedLines(written, x.before, x.after, x.beside)),
    ...wrongDayLine(writtenWords(written, nowNamed(x.before, x.after)), bookTexts(x.before)),
    ...section(
      "Drawn over what the sheet shows, each a fault to clear:",
      chartsOver(x.sent, x.before, x.after),
    ),
    ...section("Drawn as 0 in Excel, each a fault to clear:", chartTextsNew(x.before, x.after).map(chartTextsLine)),
    ...section(
      "Text Excel draws too faint to read, each a fault to clear:",
      faintLines(x.before, x.after, written),
    ),
    ...sections(x, facts, none, values),
  ];
  // "As it was" only when the receipt names nothing else the save changed.
  const was =
    none === null && rest.length === 0 ? " Everything else in the file is as it was." : "";
  // The looks one format.md line sends in parts, a cell's look copied and words set over it, are one change.
  const n = new Set(written.map((e) => (e.kind === "look" ? e.from : e))).size;
  const head = `Saved ${x.name}: ${n} ${n === 1 ? "change" : "changes"} written${refused.length === 0 ? "" : `, ${refused.length} not`}. ${UNDRAWN}${was}`;
  const lines = writtenLines(written, x, many, named, x.problems);
  return [head, ...(none === null ? [] : [none]), ...lines, ...(stored === null ? [] : [stored]), ...rest].join("\n");
}
