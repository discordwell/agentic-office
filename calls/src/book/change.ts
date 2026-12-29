// change on a workbook: the edits written by the save the command makes, in memory, every formula worked out again, and
// everything that is different then.
import { lineText, whyNot, type Problem, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { saveBook, type Files, type Saved } from "@agentic-office/service/folder/xlsx";
import { pivotsText } from "@agentic-office/contracts";
import { cellsWithout, type AsOfWhat } from "@agentic-office/service/core/calc";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { callUnread } from "../asked.ts";
import { formatA1, parseA1, type SheetKey } from "@agentic-office/types";
import type { ChangeOptions, Edit, Note, Refusal, Refused, Reason } from "../types.ts";
import { macroNotes, signatureNotes } from "../kept.ts";
import { faultSaid } from "../said.ts";
import { broughtBy, Lines, linesBy, unsaid, type Said } from "../stands.ts";
import { withCuts } from "./cuts.ts";
import { lineShowing } from "../book-pairs/lines.ts";
import { withBooks } from "./links.ts";
import { withNames } from "./names.ts";
import { addressOf, cellSaid } from "./address.ts";
import { changesOf } from "./changes.ts";
import { LIMIT_MS, whyEmpty } from "./empty.ts";
import { calculator } from "./calculator.ts";
import { bookReady, type Book } from "./open.ts";
import { planned, type Numbered, type Planned } from "./plan.ts";
import { isReader, readerOf } from "./reader.ts";
import { refusalSaid, sentence } from "./said.ts";
import { CheckFailed, inMemory, openTurn, withStyles, workedOut, type InMemory, type Writing } from "./session.ts";
import type { BookChange, BookChanged, BookEdit, BookMoved } from "./types.ts";

/** A save here is cut short by nothing: only its formulas have a limit. */
const NO_LIMIT = { seconds: Number.POSITIVE_INFINITY, left: () => Number.POSITIVE_INFINITY };

interface Made {
  /** Null: the file is as it was given. */
  readonly file: Uint8Array | null;
  readonly changes: readonly BookChange[];
  readonly moved: readonly BookMoved[];
  readonly notes: readonly Note[];
}
type Outcome = { readonly ok: true; readonly made: Made } | { readonly ok: false; readonly refused: readonly Refusal[] };

export async function changeBook(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<BookChanged | Refused> {
  const unread = callUnread(edits, options);
  if (unread !== null) return { ok: false, refused: [unread] };
  const { author, allOrNothing = true, onlyAsked = true, now = new Date(), tracked, limitMs = LIMIT_MS } = options;
  const reader = readerOf({ ...options, now });
  if (!isReader(reader)) return { ok: false, refused: [reader] };
  const opened = await bookReady(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const end = performance.now() + limitMs;
  // The engine gets ready beside what this thread does until it has something for it.
  if (opened.book.model.sheets.some((s) => s.cells.parts.some((p) => (p.columns?.formulas.size ?? 0) > 0))) calculator().start();
  const writing: Writing = { author, now, reader, onlyAsked, limitMs, left: () => Math.max(0, Math.floor(end - performance.now())) };
  const own = inMemory(opened.file, opened.book);
  const was = bringsLooks(edits) ? withStyles(own) : own;
  const books = options.books === undefined ? { at: was, notes: [] } : await withBooks(was, options.books, edits, reader, writing.left());
  if ("code" in books) return { ok: false, refused: [books] };
  const refused: Refusal[] = [];
  const all = [...(edits as readonly BookEdit[]).entries()];
  let named = await withNames(books.at, all, reader, writing.left());
  if ("refused" in named) {
    const not = named.refused;
    if (allOrNothing) return { ok: false, refused: not };
    refused.push(...not);
    named = await withNames(books.at, all.filter(([k]) => !not.some((r) => r.edit === k)), reader, writing.left());
    if ("refused" in named) return { ok: false, refused: [...refused, ...named.refused] };
  }
  const given: Given = { was, at: named.at, writing, named: named.of, notes: [...books.notes, ...named.notes] };
  if (edits.length === 0) return anew(file, opened.book, given, [options.now, options.country, options.timeZone].some((x) => x !== undefined) ? "all" : "missing");
  // The edits that can be made are made without the others, from the file as it was given: no edit is half done.
  let { left } = named;
  while (left.length + named.of.size > 0) {
    const outcome = await tried(given, left);
    if (outcome.ok) {
      const { file: bytes, changes, moved, notes } = outcome.made;
      const more = [...(tracked === true ? [NOT_TRACKED] : []), ...(bytes !== null ? [...macroNotes(opened.book.doc, changes, moved), ...signatureNotes(opened.book.doc)] : [])];
      return { ok: true, format: "workbook", file: bytes ?? file, changes, moved, notes: [...given.notes, ...notes, ...more], refused: inOrder(refused) };
    }
    const why = outcome.refused.length > 0 ? outcome.refused : [await failing(given, left)];
    refused.push(...why);
    if (allOrNothing || why.some((r) => r.edit === null)) return { ok: false, refused: inOrder(refused) };
    const not = new Set(refused.map((r) => r.edit));
    left = left.filter(([k]) => !not.has(k));
  }
  return { ok: true, format: "workbook", file, changes: [], moved: [], notes: [], refused: inOrder(refused) };
}

/** With no edit: every formula worked out for the day and the country given, or those with no value where none is. */
async function anew(file: Uint8Array, book: Book, { was: before, at, writing, notes: known }: Given, what: AsOfWhat): Promise<BookChanged> {
  const { at: after, older } = await workedOut(at, writing.reader, what, writing.left());
  const why = (cell: string): Reason => {
    const own = older.get(cell);
    return own === undefined ? { code: "not_computed", said: "It was not worked out here: Excel does as it opens the file." } : { code: own.code, said: sentence(own.why) };
  };
  const { changes, anew: others } = after === before ? { changes: [], anew: [] } : changesOf({ before, after, written: [], editOf: () => undefined, cuts: [], named: new Map(), habits: writing.reader.habits, empty: why });
  const { model } = after.book;
  const valueless = new Set(cellsWithout(model).map((c) => placeOf(model, c.at)));
  const [first, ...more] = [...older.keys()].filter((at) => !valueless.has(at));
  const kept: Note[] = first === undefined ? [] : [{ code: "values_kept", line: null, said: `${more.length === 0 ? `The formula in ${first} keeps` : `${more.length + 1} formulas keep`} the value the file has${more.length === 0 ? "" : `, the first in ${first}`}: ${why(first).said}` }];
  const notes = [...known, ...kept, ...workedOutAnew(others), ...valuesMissing(model, changes), ...(after === before ? [] : [...macroNotes(book.doc, changes, []), ...signatureNotes(book.doc)])];
  return { ok: true, format: "workbook", file: after === before ? file : new Uint8Array(after.file.bytes), changes, moved: [], notes, refused: [] };
}

const placeOf = (model: WorkbookModel, at: { readonly sheet: SheetKey; readonly row: number; readonly col: number }): string =>
  addressOf(model.sheets.find((s) => s.key === at.sheet)?.name ?? "", cellSaid(at.row, at.col));

/** The words of an edit that may give a cell a look: a line's, a day, a formula that comes to one, cells that bring theirs. */
const LOOKS = /^(?:text|typed|formula|date|copy|move|table)$/u;
/** Whether an edit may give a cell a look, as an answer to a comment and a rule for what cells take never do; `met`: what a list that holds itself leads back to. */
function bringsLooks(e: unknown, met = new Set<unknown>()): boolean {
  if (typeof e !== "object" || e === null || e instanceof Uint8Array || met.has(e) || "answer" in e || "takes" in e) return false;
  met.add(e);
  return Array.isArray(e) ? e.some((x) => bringsLooks(x, met)) : Object.entries(e).some(([key, v]) => LOOKS.test(key) || bringsLooks(v, met));
}

const inOrder = (refused: readonly Refusal[]): Refusal[] => [...refused].sort((a, b) => (a.edit ?? -1) - (b.edit ?? -1));

const NOT_TRACKED: Note = { code: "not_tracked", line: null, said: "A workbook tracks no changes: these are written directly." };
interface Given {
  /** The file as it was given, and with its names and what it remembers of the workbooks handed in. */
  readonly was: InMemory;
  readonly at: InMemory;
  readonly writing: Writing;
  /** The edits that gave names, by the names in small letters. */
  readonly named: ReadonlyMap<string, number>;
  /** What the names and the workbooks handed in left to say. */
  readonly notes: readonly Note[];
}

/** The edits written in a save of their own; or why nothing of them stands, with none named where a check of the file failed. */
async function tried(given: Given, edits: Numbered): Promise<Outcome> {
  const { was, writing } = given;
  let cut = await withCuts(given.at, edits, writing.reader, writing.left());
  if ("refused" in cut) return { ok: false, refused: cut.refused };
  let plan = planned(cut.at, edits, writing.reader, writing);
  if (plan.refused.length === 0 && plan.room.length > 0) {
    const roomy = await withCuts(given.at, edits, writing.reader, writing.left(), plan.room);
    if (!("refused" in roomy)) cut = roomy;
    plan = planned(cut.at, edits, writing.reader, writing, new Set(plan.room.map(({ k }) => k)));
  }
  const now = cut.at;
  if (plan.refused.length > 0) return { ok: false, refused: plan.refused };
  const files = (at: InMemory, changed: ReadonlyMap<string, string>): Files => ({
    changed: [...changed].flatMap(([path, text]) => (at.layout.files.get(path)?.text === text ? [] : [path])),
    text: (path) => changed.get(path) ?? at.layout.files.get(path)?.text ?? null,
  });
  let saved: Saved<InMemory>;
  try {
    saved = await saveBook<InMemory>({
      now,
      limit: NO_LIMIT,
      layoutMs: 0,
      onlyAsked: writing.onlyAsked,
      asGiven: true,
      files: files(now, plan.files),
      beside: plan.beside,
      open: (from) => openTurn(writing, from),
      stepped(after, kept) {
        plan.follow(kept);
        return files(after, kept);
      },
    });
  } catch (error) {
    if (error instanceof CheckFailed) return { ok: false, refused: [] };
    throw error;
  }
  if (saved.problems.some((p) => p.fault === true)) return { ok: false, refused: [] };
  const refused = refusedBy(saved, plan);
  if (refused.length > 0) return { ok: false, refused };
  if (saved.end.file === was.file) return { ok: true, made: { file: null, changes: [], moved: [], notes: [...plan.notes, ...idle(edits, new Set())] } };
  const written = saved.sent.applied.flatMap((a) => a.edits);
  const { changes, moved, did, together, anew: others } = changesOf({
    before: was,
    after: saved.end,
    written,
    editOf: (e) => plan.editOf(e.from),
    cuts: cut.cuts,
    named: given.named,
    habits: writing.reader.habits,
    empty: whyEmpty(saved.sent.applied.map((a) => a.result.recalc), writing.limitMs),
  });
  // What was written on a sheet the call adds is told with the sheet.
  const fresh = new Set(changes.flatMap((c) => (c.part === "sheets" && c.kind === "added" ? [c.sheet] : [])));
  const told = new Set([...did, ...written.flatMap((e) => { const all = plan.editsOf(e.from); return (e.kind !== "tab" && fresh.has(e.sheet)) || all.some((k) => did.has(k)) ? all : []; })]);
  const lost = lostWords(was, saved.end, edits.filter(([k]) => told.has(k)), changes, together);
  if (lost.length > 0) return { ok: false, refused: lost };
  const notes = [...plan.notes, ...[...saved.notes, ...saved.sent.said].map((words): Note => ({ code: "said", line: null, said: sentence(words) })), ...pivotsOlder(saved), ...valuesStood(saved), ...workedOutAnew(others), ...looksLost(now, changes), ...(edits.some(([, e]) => "breaks" in e) ? referencesBroken(changes) : []), ...readsPast(saved), ...valuesMissing(saved.end.book.model, changes)];
  return { ok: true, made: { file: saved.end.file.bytes, changes, moved, notes: [...notes, ...idle(edits, told)] } };
}

/**
 * The words of the edits that do not stand in the file made where each put them: in the cells that its changes are of.
 * Where rows go into another order in the same call, any change's; and on a new sheet, which is one change with all in it.
 */
function lostWords(was: InMemory, now: InMemory, edits: Numbered, changes: readonly BookChange[], together: ReadonlyMap<number, ReadonlySet<number>>): Refusal[] {
  const isPlaced = !edits.some(([, e]) => ["sort", "move", "copy", "removeDoubles"].some((what) => what in e));
  const cellsIn = ({ book: { model } }: InMemory, sheet: string | null, cells: string | null): string[] => {
    const own = model.sheets.find((s) => s.name === sheet);
    const p = cells === null ? null : parseA1(cells);
    const area = p?.ok === true ? p.range : own?.used;
    if (own === undefined || area == null) return [];
    const bottom = Math.min(area.bottom, own.used?.bottom ?? 0);
    return Array.from({ length: Math.max(0, bottom - area.top + 1) }, (_, k) => own.cells.row(area.top + k)).flatMap((row) => row.flatMap((c) => (c.at.col < area.left || c.at.col > area.right ? [] : [lineText(c, model)])));
  };
  const told = linesBy(changes, (c) => (c.edit === undefined || !isPlaced || (c.part === "sheets" && c.kind === "added") ? [] : [...(together.get(c.edit) ?? [c.edit])]), (c) => [c.now ?? "", ...(c.kind === "removed" ? [] : cellsIn(now, c.sheet, c.cells))]);
  // A row's line has all its cells, and its change those alone that hold something else.
  const names = new Map(changes.flatMap((c) => (c.oldLine === null ? [] : [[c.oldLine, c.line] as const])));
  const rowNow = (name: string): Lines[] => {
    const p = parseA1(names.get(name) ?? name);
    return p.ok ? [new Lines([cellsIn(now, p.sheet, formatA1(p.range, null)).join(" ")])] : [];
  };
  return unsaid(
    edits.map(([edit, e]) => {
      const p = "cell" in e ? parseA1(e.cell) : "cells" in e ? parseA1(e.cells) : null;
      const had = p?.ok === true ? new Lines(cellsIn(was, p.sheet, formatA1(p.range, null))) : null;
      // A new sheet is told with its cells, and not with what is remarked on them.
      const isRemark = "comment" in e && p?.ok === true && changes.some((c) => c.part === "sheets" && c.kind === "added" && c.sheet === p.sheet);
      return { edit, said: isRemark ? [] : broughtBy(e, wordsShown), there: [...told(edit), ...(had === null ? [] : [had]), ...("line" in e ? rowNow(e.line) : [])] };
    }),
  );
}

/** The words of a row's line that an edit gives, but for what a workbook may read as a number, a day or a formula; "" for a line of another part. */
const wordsShown = (text: string): Said => ({ of: "", words: text.split(/(?<!\\)\|/u).slice(1).filter((t) => !/[\d=→]|^\s*(?:true|false)\s*$/iu.test(t)).join(" ") });

/** The cells of a running total right under new rows: each keeps its formula, which does not count them. */
function readsPast({ end, sent }: Saved<InMemory>): Note[] {
  const past = sent.applied.flatMap((a) => a.result.structure.flatMap((s) => s.past ?? []));
  if (past.length === 0) return [];
  return past.flatMap(({ at, keeps, on }) => {
    const p = parseA1(at);
    const sheet = p.ok ? end.book.model.sheets.find((s) => s.name === p.sheet) : undefined;
    if (!p.ok || sheet === undefined) return [];
    return [{ code: "reads_past", line: lineShowing(end.book.model, sheet, p.range.top, p.range.left), said: `${at} keeps its formula, ${keeps}, which reads past what was put in above it: ${on} goes on from there.` }];
  });
}

/** The formulas that have another value though nothing they read changed. */
function workedOutAnew([first, ...more]: readonly string[]): Note[] {
  if (first === undefined) return [];
  const [who, goes, it] = more.length === 0 ? [`The formula in ${first} has another value`, "it goes", "it"] : [`${more.length + 1} formulas have another value, the first in ${first}`, "they go", "them"];
  return [{ code: "worked_out_elsewise", line: null, said: `${who}, though nothing ${more.length === 0 ? "it reads" : "they read"} changed: ${goes} by the day or the country, or the file had no value for ${it}.` }];
}

/** The formulas of the file given back that no value stands for and no change tells of. */
function valuesMissing(model: WorkbookModel, changes: readonly BookChange[]): Note[] {
  const told = new Set(changes.flatMap((c) => (c.empty === undefined ? [] : [addressOf(c.sheet ?? "", c.cells ?? "")])));
  const missing = cellsWithout(model).map((c) => placeOf(model, c.at)).filter((at) => !told.has(at));
  const [first, ...more] = missing;
  if (first === undefined) return [];
  const who = more.length === 0 ? `The formula in ${first} has no value in the file` : `${missing.length} formulas have no value in the file, the first in ${first}`;
  const then = "ao does not work them out, and Excel does as it opens the file";
  return [{ code: "values_missing", line: null, said: `${who}: ${more.length === 0 ? then.replaceAll("them", "it") : then}.` }];
}

/** The formulas that keep their value though they may read what the call changed. */
function valuesStood({ sent }: Saved<InMemory>): Note[] {
  const [first, ...more] = new Set(sent.applied.flatMap(({ result }) => result.recalc.stood ?? [])).values().map((at) => at.replaceAll("$", ""));
  if (first === undefined) return [];
  const [who, its, it] = more.length === 0 ? [`The formula in ${first} keeps its value`, "it reads", "it"] : [`${more.length + 1} formulas keep their values, the first in ${first}`, "they read", "them"];
  return [{ code: "value_unsure", line: null, said: `${who}: ao cannot tell whether ${its} what changed, and Excel works ${it} out as it opens the file.` }];
}

/** The pivot tables that show what their lists held before. */
function pivotsOlder({ sent }: Saved<InMemory>): Note[] {
  const pivots = sent.applied.flatMap((a) => a.result.notes.flatMap((n) => (n.note === "pivot_older" ? n.pivots : [])));
  const last = new Map(pivots.map((p) => [`${p.sheet}!${p.name}`, p]));
  return last.size === 0 ? [] : [{ code: "pivot_older", line: null, said: sentence(pivotsText([...last.values()])) }];
}

/** So many formulas are named by the note; `changes` has all of them. */
const BROKEN_NAMED = 100;
/** The formulas, names, rules and charts that named what an edit took out knowingly, and what they said. */
function referencesBroken(changes: readonly BookChange[]): Note[] {
  const count = (text: string | null | undefined): number => (text ?? "").split("#REF!").length - 1;
  const broken = changes.flatMap((c) => {
    const [was, now] = [c.held[0]?.formula ?? c.was, c.holds[0]?.formula ?? c.now];
    if (c.kind !== "text" || count(now) <= count(was)) return [];
    return [`${c.part === "cells" ? addressOf(c.sheet ?? "", c.cells ?? "") : c.line.replace(/^names:/u, "the name ")} said ${was ?? ""}`];
  });
  if (broken.length === 0) return [];
  const more = broken.length - BROKEN_NAMED;
  return [{ code: "references_broken", line: null, said: `${broken.length === 1 ? "One formula has" : `${broken.length} formulas have`} #REF! where ${broken.length === 1 ? "it" : "they"} named what went: ${broken.slice(0, BROKEN_NAMED).join("; ")}${more > 0 ? `; and ${more} more, which \`changes\` has` : ""}.` }];
}

/** The cells whose words had several looks and have one now. */
function looksLost({ book }: InMemory, changes: readonly BookChange[]): Note[] {
  const rich = changes.filter((c) => {
    const [held] = c.held;
    const p = held === undefined || c.kind !== "text" ? null : parseA1(held.cell);
    const sheet = book.model.sheets.find((s) => s.name === held?.sheet);
    return p?.ok === true && sheet?.cells.get(p.range.top, p.range.left)?.rich === true;
  });
  return rich.map((c) => ({ code: "looks_lost", line: c.line, said: `The words that stood in ${addressOf(c.sheet ?? "", c.cells ?? "")} had parts of different looks. The new ones have the look of the cell.` }));
}

/** The last of the fewest first edits that fail without the others, where a check of the file names none. */
async function failing(given: Given, edits: Numbered): Promise<Refusal> {
  let [passes, fails] = [0, edits.length];
  while (fails - passes > 1) {
    const half = (passes + fails) >> 1;
    const r = await tried(given, edits.slice(0, half));
    if (r.ok || r.refused.length > 0) passes = half;
    else fails = half;
  }
  return {
    edit: edits[fails - 1]?.[0] ?? null,
    code: "check_failed",
    said: faultSaid(null),
  };
}

/** What the save refused, by the edit it comes from. */
function refusedBy(saved: Saved<InMemory>, plan: Planned): Refusal[] {
  const out = new Map<string, Refusal>();
  const put = (edit: number | undefined, code: string, words: string): void => {
    const r = { edit: edit ?? null, code, said: words };
    out.set(`${r.edit} ${r.said}`, r);
  };
  for (const { edit, reason } of saved.sent.refused)
    put(plan.editOf(edit.from), WRITTEN_TWICE.test(whyNot(reason)) ? "cell_twice" : reason.code, refusalSaid(reason, typedIn(edit)));
  for (const p of saved.problems) put(problemOf(p, plan), WRITTEN_TWICE.test(p.why) ? "cell_twice" : "line_unread", sentence(p.why));
  return [...out.values()];
}

/** The words of ao for a cell that two lines write, or a line and a typed edit: the one code covers them all. */
const WRITTEN_TWICE = /^(?:line \d+ writes \S+ too;|a second line for |another new list of this )/iu;

/** The formula an edit types, for the words of a refusal that names what to write in its place. */
function typedIn(e: SheetEdit): { readonly formula: string; readonly at: string } | undefined {
  if (e.kind === "fill") return { formula: e.formula, at: e.range };
  return e.kind === "set" && typeof e.value === "string" && e.value.startsWith("=") ? { formula: e.value, at: e.at } : undefined;
}

const problemOf = (p: Problem, plan: Planned): number | undefined =>
  p.line === null ? undefined : (plan.editOf({ file: p.file, lines: [p.line], ...(p.anew === true ? { gone: true as const } : {}) }) ?? plan.editOf({ file: p.file, lines: [p.line], gone: true }));

/** A note for each edit that left the file as it was; `did`: those that changed something. */
const idle = (edits: Numbered, did: ReadonlySet<number | undefined>): Note[] =>
  edits.flatMap(([k]) =>
    did.has(k) ? [] : [{ code: "nothing_to_change", line: null, said: `Edit ${k} changed nothing: the file has already what it asks for.` }],
  );
