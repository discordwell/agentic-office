// A workbook save's receipt: each line written, in the folder's words; each line not written with its whole
// reason; every cell that now shows an error, and each that showed nothing and now shows a value in a gap a fill
// wrote (appeared.ts); each row it wrote that leaves empty a cell the rest of its table fills (unfilled.ts); each date
// it wrote that the workbook gave nowhere (dates-said.ts); what an insert or a delete moved; text and numbers that
// print cut off now and did not before; and what else the save did, each under its own heading. Short for a small
// edit.
import { FAINT, printPagesText, type PrintPages } from "@agentic-office/contracts";
import {
  pastFirstPage,
  printEstimate,
  printPagesOf,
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
  offListLines,
  unfilledLines,
  unvalued,
  valuesChanged,
  whyNot,
  wordsOfClass,
  type Facts,
  type From,
  type Problem,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import { columnLetters, formatA1, parseA1, type XfIndex } from "@agentic-office/types";
import { UNSOURCED, unsourcedDates } from "../dates-said.ts";
import { chartsOver } from "./charts-over.ts";
import { bookTexts, writtenWords } from "./dates.ts";
import type { Sent } from "./send.ts";

/** Lines written that the receipt names one by one; past this many it counts the rest. */
const NAMED = 14;

const where = (f: From): string => {
  const [a, z] = [f.lines[0], f.lines.at(-1)];
  if (a === undefined) return f.file;
  return a === z ? `${f.file} line ${a}` : `${f.file} lines ${a} to ${z}`;
};
const shortText = (s: string): string => (s.length > 70 ? `${s.slice(0, 67)}…` : s);

/** One edit as the receipt says it was written. */
function writtenText(e: SheetEdit): string {
  const f = e.from;
  switch (e.kind) {
    case "set":
      return `${e.at} ${e.under !== undefined ? `(new ${e.under.axis === "rows" ? "row" : "column"})` : f.before === "" ? "(empty)" : shortText(f.before.split(" → ")[0] ?? "")} → ${f.after === "" ? "(empty)" : shortText(f.after.split(" → ")[0] ?? "")}`;
    case "fill":
      return `${e.range} filled with ${e.formula}`;
    case "note":
      return e.text === null
        ? `note on ${e.at} deleted`
        : `note on ${e.at} ${f.before === "" ? "added" : "changed"}`;
    case "insert":
      return `${lines(e.count, e.axis)} inserted after ${e.axis === "rows" ? `row ${e.after}` : `column ${columnLetters(Math.max(1, e.after))}`}`;
    case "delete": {
      const name = (n: number): string => (e.axis === "rows" ? String(n) : columnLetters(n));
      const span = e.last === e.first ? name(e.first) : `${name(e.first)} to ${name(e.last)}`;
      return `${e.axis === "rows" ? "row" : "column"}${e.last === e.first ? "" : "s"} ${span} deleted`;
    }
    case "tab":
    case "view":
    case "look":
    case "chart":
    case "rule":
      return shortText(f.after === "" ? `${f.before} removed` : f.after);
  }
}

const lines = (n: number, axis: "rows" | "cols"): string =>
  `${n} ${axis === "rows" ? "row" : "column"}${n === 1 ? "" : "s"}`;

/** Written edits grouped by file and line, so a row line's cells read as one. */
function writtenLines(edits: readonly SheetEdit[]): string[] {
  const byLine = new Map<string, string[]>();
  for (const e of edits) {
    const key = `${where(e.from)}`;
    byLine.set(key, [...(byLine.get(key) ?? []), writtenText(e)]);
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

function notWritten(problems: readonly Problem[], sent: Sent): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const p of problems)
    out.push(
      `- ${p.file}${p.line === null ? "" : ` line ${p.line}`}: ${shortText(p.text)}: ${p.why}.`,
    );
  for (const r of sent.refused) {
    const line = `- ${where(r.edit.from)}: ${writtenText(r.edit)}: not written, since ${whyNot(r.reason)}.`;
    if (!seen.has(line)) out.push(line);
    seen.add(line);
  }
  return out;
}

/**
 * Columns that print cut off or as ### now and did not before the save: text the save wrote by its cells and the width
 * that shows them, other text and ### counted.
 */
function cutNow(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
): string[] {
  const was = (s: SheetModel): Map<number, { cells: number; cut: number }> => {
    const b = before.sheets.find((x) => x.name === s.name);
    return new Map(b === undefined ? [] : narrowColumns(before, b).map((n) => [n.col, n] as const));
  };
  const written = cutWritten(after, edits);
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
}

/** Areas named one by one in the line of cells with no value; past this many the rest are counted. */
const AREAS = 12;

/** The cells of `why` that still hold no value after the save, with why, grouped by reason: "A19: it uses …". */
function reasons(why: ReadonlyMap<string, string>, after: WorkbookModel): string[] {
  const by = new Map<string, string[]>();
  for (const [at, detail] of why) {
    const p = parseA1(at);
    const sheet = p.ok ? after.sheets.find((s) => s.name === (p.sheet ?? s.name)) : undefined;
    const c = p.ok ? sheet?.cells.get(p.range.top, p.range.left) : undefined;
    if (c === undefined || c.formula === null || c.cached !== null) continue;
    const ats = by.get(detail);
    if (ats === undefined) by.set(detail, [at]);
    else ats.push(at);
  }
  return [...by].map(
    ([detail, ats]) =>
      `${ats.slice(0, 4).join(", ")}${ats.length > 4 ? ` and ${ats.length - 4} more` : ""}: ${detail}`,
  );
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
  const why = reasons(facts.why, x.after);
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

/** Text that sets the printed width, with what the sheet prints once that text is wrapped in its column. */
function runsText(spill: NonNullable<PrintEstimate["spill"]>, wrapped: number): string {
  const { row, col } = spill.at;
  const at = formatA1({ top: row, left: col, bottom: row, right: col }, null);
  const pages = wrapped === 1 ? "one page" : `${wrapped} pages`;
  return `${at}'s text runs to column ${columnLetters(spill.to)} and sets that width: \`wrap\` on a line for column ${columnLetters(col)}'s cells in format.md keeps it in its column, so the sheet prints ${pages} across`;
}

/**
 * The one fix that makes a sheet read on paper, to set without asking, where it prints more than one page across with
 * no column repeated at the left of the pages after the first, by what lies past its first page. Rows of cells: one
 * page wide at the scale that comes to, turned when that scale is faint; where that scale is small type, its key
 * columns repeated on each page, said to cut a text that runs past them, as a title in A1 does. Only charts: a
 * repeated column does not help them, so one page wide, or a move onto the first page where that is faint. Where text
 * that runs past the last value sets the width, wrapping it comes first and the fix is for the sheet so wrapped. null
 * where it prints one page across, repeats columns, or nothing that shows lies past.
 */
function readableLine(after: WorkbookModel, s: SheetModel, now: PrintPages): string | null {
  if (now.wide === 1 || now.left !== undefined) return null;
  const e = printEstimate(after, s);
  const runs = e.spill === null ? null : runsText(e.spill, e.bare.wide);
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
    `set it without asking: ${runs === null ? fix : `${runs}; after that, ${fix}`}`;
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

/**
 * Each sheet the save wrote that now prints more pages across, or a page of nothing, where no print set-up said so:
 * else only ao look shows it, often after the folder is closed. A sheet the save wrote that prints more than one page
 * across with nothing to tell its rows apart on the later pages is named with how to print it readably.
 */
function printsMore(x: ReceiptInput, said: readonly string[]): string[] {
  const wrote = new Set(
    x.sent.applied.flatMap((a) => a.edits.map((e) => ("sheet" in e ? e.sheet : ""))),
  );
  return x.after.sheets.flatMap((s) => {
    const b = x.before.sheets.find((y) => y.name === s.name);
    if (s.kind !== "worksheet" || b === undefined || !wrote.has(s.name)) return [];
    const [was, now] = [printPagesOf(x.before, b), printPagesOf(x.after, s)];
    const readable = readableLine(x.after, s, now);
    const more = now.wide > was.wide || (now.blank !== undefined && was.blank === undefined);
    const told = said.some((l) => l.startsWith(`${s.name} `));
    return [
      ...(told || !more
        ? []
        : [
            `${s.name} ${printPagesText(now)}; before this save, ${was.wide} wide and ${was.tall} tall`,
          ]),
      ...(readable === null ? [] : [readable]),
    ];
  });
}

/** A heading and its lines, or nothing when it has none: every line under a heading is of that heading. */
const section = (heading: string, lines: readonly string[]): string[] =>
  lines.length === 0 ? [] : [heading, ...lines.map((l) => `- ${l}`)];

/** What the save did besides the lines it wrote, each under its own heading. */
function sections(x: ReceiptInput, facts: Facts, none: string | null): string[] {
  const values = valuesChanged(
    x.before,
    x.after,
    x.sent.applied.flatMap((a) => a.edits),
  );
  const left = none === null ? reasons(facts.why, x.after) : [];
  return [
    ...section(
      "Cut off in print now:",
      cutNow(
        x.before,
        x.after,
        x.sent.applied.flatMap((a) => a.edits),
      ),
    ),
    ...section("Set by the save so the sheet reads whole, part of its look:", facts.readable),
    ...section("Other formula cells worked out again:", values === null ? [] : [values]),
    ...section("How it prints now:", [...facts.printing, ...printsMore(x, facts.printing)]),
    ...section(
      "Also:",
      [
        ...x.notes,
        ...x.sent.said,
        ...offListLines(
          x.after,
          x.sent.applied.flatMap((a) => a.edits),
        ),
        ...facts.other,
        ...left.map((l) => `left for Excel to work out when it opens the file: ${l}`),
      ].map((o) => inLooks(o, x.after)),
    ),
  ];
}

export function xlsxReceipt(x: ReceiptInput): string {
  // Each line once: a fill or a look over more cells than a call takes is sent in bands that share its edit.
  const written = [...new Set(x.sent.applied.flatMap((a) => a.edits))];
  const refused = notWritten(x.problems, x.sent);
  // A save that wrote nothing left the file as it was: there is nothing to compare, but what its lines kept.
  if (written.length === 0)
    return [
      refused.length === 0
        ? `Nothing written: every changed line asks for what ${x.name} holds already.`
        : `Not saved: ${x.name} is as it was; no line could be written.`,
      ...(refused.length === 0 ? [] : ["Not written, to fix:", ...refused]),
      ...section("Also:", x.notes),
    ].join("\n");
  const facts = factsAfter(
    x.sent.applied.map((a) => a.result),
    x.after,
  );
  const errors = errorsNow(facts.errors, x.after);
  const shows = appeared(x.before, x.after, written);
  const none = noValueLine(x, facts);
  const rest = [
    ...section("Moved with the rows and columns:", facts.moved),
    ...(refused.length === 0 ? [] : ["Not written, to fix:", ...refused]),
    ...(errors.length === 0 ? [] : [`Cells that now show an error: ${errors.join("; ")}.`]),
    ...(shows === "" ? [] : [`Cells that showed nothing and now show a value: ${shows}.`]),
    ...section("Left empty in a row this save wrote:", unfilledLines(x.after, written)),
    ...section(UNSOURCED, unsourcedDates(writtenWords(written), bookTexts(x.before))),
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
    none === null && rest.length === 0 ? " Everything else in the file is as it was." : "";
  const head = `Saved ${x.name}: ${written.length} ${written.length === 1 ? "change" : "changes"} written${refused.length === 0 ? "" : `, ${refused.length} not`}.${was}`;
  return [head, ...(none === null ? [] : [none]), ...writtenLines(written), ...rest].join("\n");
}
