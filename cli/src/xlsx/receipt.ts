// A workbook save's receipt: each line written, in the folder's words; each line not written with its whole
// reason; every cell that now shows an error, and each that showed nothing and now shows a value in a gap a fill
// wrote (appeared.ts); each row it wrote that leaves empty a cell the rest of its table fills (unfilled.ts); each date
// it wrote that the workbook gave nowhere (dates-said.ts); what an insert or a delete moved; text and numbers that
// print cut off now and did not before; and what else the save did, each under its own heading. Short for a small
// edit.
import { FAINT, printPagesText, type PrintPages } from "@agentic-office/contracts";
import { plural } from "@agentic-office/contracts/view";
import {
  pastFirstPage,
  printEstimate,
  printPagesOf,
  splitOf,
  splitText,
  type PrintEstimate,
} from "@agentic-office/service/core/printing";
import { narrowColumns } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import {
  appeared,
  cutLine,
  cutWritten,
  factsAfter,
  faintLines,
  lookedCells,
  nowNamed,
  offListLines,
  unfilledLines,
  unvalued,
  valuesChanged,
  wordsOfClass,
  type Facts,
  type Problem,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import { columnLetters, formatA1, parseA1, type XfIndex } from "@agentic-office/types";
import { UNSOURCED } from "../dates-said.ts";
import { chartsCut } from "./charts-cut.ts";
import { chartsOver } from "./charts-over.ts";
import { unsourcedLines } from "./dates.ts";
import { frozenTall } from "./frozen-tall.ts";
import type { Folders } from "./lines-now.ts";
import { notWritten, sameLines, writtenLines } from "./lines-written.ts";
import type { Sent } from "./send.ts";
import { unwrittenReads } from "./unwritten-reads.ts";

/**
 * Columns that print cut off or as ### now and did not before the save: text the save wrote by its cells and the width
 * that shows them, other text and ### counted. The edits name each sheet as laid out; `named` gives its name now, which
 * a rename in the same save changed.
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
  const counted = after.sheets.flatMap((s) => {
    if (s.kind !== "worksheet") return [];
    const old = was(s);
    return narrowColumns(after, s).flatMap((n) => {
      const mine = written.find((w) => w.sheet === s && w.col === n.col)?.rows.length ?? 0;
      const [hashes, cut] = [
        n.cells - (old.get(n.col)?.cells ?? 0),
        n.cut - (old.get(n.col)?.cut ?? 0) - mine,
      ];
      if (hashes <= 0 && cut <= 0) return [];
      const what = [
        ...(hashes > 0 ? [`${hashes} more cells show ###`] : []),
        ...(cut > 0 ? [`${cut} more texts are cut off by the next cell`] : []),
      ];
      return [
        `${s.name} column ${columnLetters(n.col)}: ${what.join(", ")}: widen it in format.md, or wrap the text`,
      ];
    });
  });
  return [...counted, ...written.map(cutLine)];
}

/** Errors the save's writes made that the workbook still shows. */
function errorsNow(errors: readonly string[], after: WorkbookModel): string[] {
  return errors.filter((e) => {
    const [at = ""] = e.split(" ");
    const p = parseA1(at);
    if (!p.ok) return true;
    const sheet = after.sheets.find((s) => s.name === p.sheet) ?? after.sheets[0];
    return sheet?.cells.get(p.range.top, p.range.left)?.cached?.kind === "error";
  });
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
  readonly sent: Sent;
  readonly before: WorkbookModel;
  readonly after: WorkbookModel;
  /** The agent's files and the folder the save left, to place each line not written. */
  readonly folders?: Folders;
}

/** Areas named one by one in the line of cells with no value; past this many the rest are counted. */
const AREAS = 12;

/** Reasons named one by one in that line; past this many the rest of the cells are counted. */
const REASONS = 6;

const some = (ats: readonly string[]): string =>
  `${ats.slice(0, 4).join(", ")}${ats.length > 4 ? ` and ${ats.length - 4} more` : ""}`;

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
  return `${now.count} formula ${now.count === 1 ? "cell holds" : "cells hold"} no stored value now: ${areas}${because}. Excel works them out when it opens the file; a viewer that does not recalculate shows them empty.`;
}

/** How many columns tell a sheet's rows apart in print: those frozen at its left, else its first. */
const keyCount = (s: SheetModel): number => Math.max(1, s.frozen?.cols ?? 0);

/** Those columns in book.md's words. */
const keyColumns = (s: SheetModel): string =>
  keyCount(s) === 1 ? "column A" : `columns A to ${columnLetters(keyCount(s))}`;

/** A default: below this one page wide is small type, so its key columns repeated are the fix. */
const READABLE = 70;

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/**
 * Text that sets the printed width, with what the sheet prints once that text keeps within the other columns: cut
 * into lines down its column where those columns are wider than its own and its lines' rows are empty, else wrapped
 * in its column.
 */
function runsText(
  after: WorkbookModel,
  s: SheetModel,
  spill: NonNullable<PrintEstimate["spill"]>,
  wrapped: number,
): string {
  const { row, col } = spill.at;
  const at = formatA1({ top: row, left: col, bottom: row, right: col }, null);
  const pages = wrapped === 1 ? "one page" : `${wrapped} pages`;
  const split = splitOf(after, s, spill);
  const keep =
    split === null
      ? `\`wrap\` on a line for column ${columnLetters(col)}'s cells in format.md keeps it in its column`
      : splitText(spill, split);
  return `${at}'s text runs to column ${columnLetters(spill.to)} and sets that width: ${keep}, so the sheet prints ${pages} across`;
}

/**
 * The one fix that makes a sheet read on paper, where it prints more than one page across with no column repeated at
 * the left of the pages after the first, by what lies past its first page: to set without asking on a sheet the save
 * `made`; on a sheet the file had, whose set-up is the person's, the form to write if the person wants it. Rows of cells: one
 * page wide at the scale that comes to, turned when that scale is faint; where that scale is small type, its key
 * columns repeated on each page, said to cut a text that runs past them, as a title in A1 does. Only charts: a
 * repeated column does not help them, so one page wide, or a move onto the first page where that is faint. Where text
 * that runs past the last value sets the width, wrapping it comes first and the fix is for the sheet so wrapped. null
 * where it prints one page across, repeats columns, or nothing that shows lies past.
 */
function readableLine(after: WorkbookModel, s: SheetModel, now: PrintPages, made: boolean): string | null {
  if (now.wide === 1 || now.left !== undefined) return null;
  const e = printEstimate(after, s);
  const runs = e.spill === null ? null : runsText(after, s, e.spill, e.bare.wide);
  const fit = (landscape: boolean): number => {
    const f = printEstimate(after, { ...s, print: { ...s.print, fitWidth: true, landscape } });
    return runs === null ? f.scale : f.bare.scale;
  };
  const one = fit(s.print.landscape);
  const turned = !s.print.landscape && one < FAINT ? fit(true) : null;
  const wide = turned === null ? "` · one page wide`" : "` · one page wide · landscape`";
  const scale = turned ?? one;
  const oneWide = `${wide} on its line in book.md prints it one page across at about ${scale}%`;
  const set = (fix: string): string =>
    `${made ? "set it without asking:" : "if the person wants it on paper,"} ${runs === null ? fix : `${runs}; after that, ${fix}`}`;
  const past = pastFirstPage(after, s, keyCount(s));
  const charts = past.charts.map((n) => `chart ${n}`);
  if (!past.cells) {
    if (charts.length === 0)
      return runs === null ? null : `${s.name} prints ${now.wide} pages across because ${runs}`;
    const first = (now.columns[0] ?? "").split(":");
    const shows = first.length === 1 ? `column ${first[0]}` : `columns ${first.join(" to ")}`;
    const [run, them] = charts.length === 1 ? ["runs", "it"] : ["run", "them"];
    const move = `a new \`at\` on its line in charts.md, within those columns, moves ${them} onto the first page`;
    return `${s.name} prints ${now.wide} pages across because ${listed(charts)} ${run} past the first page, which shows ${shows}; a repeated column does not help a chart, so ${set(scale >= FAINT ? oneWide : move)}`;
  }
  const key = keyColumns(s);
  const cut = past.cut[0];
  const cuts =
    cut === undefined
      ? ""
      : `, though it cuts ${formatA1({ top: cut.row, left: cut.col, bottom: cut.row, right: cut.col }, null)}'s text, which runs past ${key}, at ${key === "column A" ? "its" : "their"} edge on the pages after the first`;
  const repeat = `\` · prints ${key} at the left of each page\` repeats ${key} on each page${cuts}`;
  const fix = scale < READABLE ? repeat : oneWide;
  const also = charts.length === 0 ? "" : `, with ${listed(charts)}`;
  return `${s.name} prints its rows across ${now.wide} pages${also}, and only the first shows ${key}; ${set(fix)}`;
}

/** Points of scale a sheet loses in one save before that is said, once it prints under FAINT. */
const SHRUNK = 5;

/**
 * Each sheet the save wrote that now prints on more or fewer pages, across or down, or a page of nothing, or in type
 * too small to read that it did not print in before, where no print set-up said so: else only ao look shows it, often
 * after the folder is closed. A sheet the save wrote that prints
 * more than one page across with nothing to tell its rows apart on the later pages is named with how to print it
 * readably, to set where the save made the sheet, offered where the file had it (by its key, a rename kept).
 */
function pagesChanged(x: ReceiptInput, said: readonly string[]): string[] {
  const named = nowNamed(x.before, x.after);
  const wrote = new Set(
    x.sent.applied.flatMap((a) => a.edits.map((e) => ("sheet" in e ? named(e.sheet) : ""))),
  );
  return x.after.sheets.flatMap((s) => {
    if (s.kind !== "worksheet" || !wrote.has(s.name)) return [];
    const b = x.before.sheets.find((y) => y.key === s.key);
    const now = printPagesOf(x.after, s);
    const readable = readableLine(x.after, s, now, b === undefined);
    if (b === undefined) return readable === null ? [] : [readable];
    const was = printPagesOf(x.before, b);
    const paged = now.wide !== was.wide || now.tall !== was.tall;
    const shrunk = now.scale < FAINT && was.scale - now.scale >= SHRUNK;
    const changed = paged || shrunk || (now.blank !== undefined && was.blank === undefined);
    const then = shrunk
      ? `${was.wide} wide and ${was.tall} tall at about ${was.scale}%`
      : `${was.wide} wide and ${was.tall} tall`;
    const told = said.some((l) => l.startsWith(`${s.name} `));
    return [
      ...(told || !changed
        ? []
        : [
            `${s.name} ${printPagesText(now)}; before this save, ${then}`,
          ]),
      ...(readable === null ? [] : [readable]),
    ];
  });
}

/** A heading and its lines, or nothing when it has none: every line under a heading is of that heading. */
const section = (heading: string, lines: readonly string[]): string[] =>
  lines.length === 0 ? [] : [heading, ...lines.map((l) => `- ${l}`)];

/** The save's notes but those on a line it did not write: they say what the line's cells were saved as. */
function notesKept(x: ReceiptInput): string[] {
  const lines = x.sent.refused.flatMap((r) =>
    r.edit.from.lines.map((n) => `${r.edit.from.file} line ${n}, `),
  );
  return x.notes.filter((n) => !lines.some((l) => n.startsWith(l)));
}

/** What the save did besides the lines it wrote, each under its own heading. */
function sections(x: ReceiptInput, facts: Facts, none: string | null): string[] {
  const values = valuesChanged(
    x.before,
    x.after,
    x.sent.applied.flatMap((a) => a.edits),
  );
  const left = none === null ? reasons(facts, x.after) : [];
  return [
    ...section(
      "Cut off in print now:",
      cutNow(
        x.before,
        x.after,
        x.sent.applied.flatMap((a) => a.edits),
        nowNamed(x.before, x.after),
      ),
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
        ...frozenTall(
          x.sent.applied.flatMap((a) => a.edits),
          x.after,
        ),
        ...x.sent.said,
        ...offListLines(
          x.after,
          x.sent.applied.flatMap((a) => a.edits),
          nowNamed(x.before, x.after),
        ),
        ...facts.other,
        ...left.map((l) => `left for Excel to work out when it opens the file: ${l}`),
      ].map((o) => inLooks(o, x.after)),
    ),
  ];
}

/** The workbook has two sheets or more, before the save or after it: its format.md lines are named with their sheet. */
const manySheets = (x: ReceiptInput): boolean =>
  Math.max(x.before.sheets.length, x.after.sheets.length) > 1;

export function xlsxReceipt(x: ReceiptInput): string {
  // Each line once: a fill or a look over more cells than a call takes is sent in bands that share its edit.
  const written = [...new Set(x.sent.applied.flatMap((a) => a.edits))];
  const many = manySheets(x);
  const refused = notWritten(x.problems, x.sent, x.folders, many, x.after, nowNamed(x.before, x.after));
  // A save that wrote nothing left the file as it was: there is nothing to compare, but what its lines kept.
  if (written.length === 0)
    return [
      refused.length === 0
        ? `Nothing written: every changed line asks for what ${x.name} holds already.`
        : `Not saved: ${x.name} is as it was; no line could be written.`,
      ...(refused.length === 0 ? [] : ["Not written, to fix:", ...refused]),
      ...section("Also:", notesKept(x)),
    ].join("\n");
  const named = nowNamed(x.before, x.after);
  const facts = factsAfter(
    x.sent.applied.map((a) => a.result),
    x.after,
    lookedCells(written, named),
  );
  const errors = errorsNow(facts.errors, x.after);
  const shows = appeared(x.before, x.after, written);
  const none = noValueLine(x, facts);
  const rest = [
    ...section("Moved with the rows and columns:", facts.moved),
    ...(refused.length === 0
      ? []
      : ["Not written, to fix:", ...refused, ...unwrittenReads(x.sent, x.after).map((l) => `- ${l}`)]),
    ...(errors.length === 0 ? [] : [`Cells that now show an error: ${errors.join("; ")}.`]),
    ...(shows === "" ? [] : [`Cells that showed nothing and now show a value: ${shows}.`]),
    ...section("Left empty in a row this save wrote:", unfilledLines(x.after, written)),
    ...section(UNSOURCED, unsourcedLines(written, x.before, x.after)),
    ...section(
      "Drawn over what the sheet shows, each a fault to clear:",
      chartsOver(x.sent, x.before, x.after),
    ),
    ...section(
      "Text Excel draws too faint to read, each a fault to clear:",
      faintLines(x.before, x.after, written),
    ),
    ...sections(x, facts, none),
  ];
  // "As it was" only when the receipt names nothing else the save changed.
  const was =
    none === null && facts.differed === null && rest.length === 0
      ? " Everything else in the file is as it was."
      : "";
  // The looks one format.md line sends in parts, a cell's look copied and words set over it, are one change.
  const n = new Set(written.map((e) => (e.kind === "look" ? e.from : e))).size;
  const head = `Saved ${x.name}: ${n} ${n === 1 ? "change" : "changes"} written${refused.length === 0 ? "" : `, ${refused.length} not`}.${was}`;
  const lines = writtenLines(written, x.after, many, named);
  const unsure = [none, facts.differed].filter((l) => l !== null);
  return [head, ...unsure, ...lines, ...rest].join("\n");
}
