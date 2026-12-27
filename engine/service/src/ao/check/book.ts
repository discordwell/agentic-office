// A workbook as it is now against the workbook as it was: what is gone from it, what reads or shows something else than
// a person would expect, and, with none to go by, what is wrong in itself.
import { parseA1, type Area } from "@agentic-office/types";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { mainDocumentPart } from "../../core/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import { sheetPackageStatements } from "../../core/checks/sheet-package.ts";
import { mends } from "../../core/sheet-write/mend.ts";
import type { SheetEdit } from "../xlsx/edits.ts";
import { blankFindings } from "./book-blanks.ts";
import { editsOf } from "./book-edits.ts";
import { colsNow, rowsNow, type LineMap, type RowMap } from "./book-rows.ts";
import { leftInBook } from "./book-left-behind.ts";
import { lostSentences } from "./book-lost-sentences.ts";
import { lostSheets } from "./book-lost-sheets.ts";
import { missedIn } from "./book-misses.ts";
import { refused, refusedIn } from "./book-refused.ts";
import { columnsTwice } from "./book-column-runs.ts";
import { refusedLists } from "./book-refused-lists.ts";
import { settingsLeft } from "./book-settings.ts";
import { leftMarks } from "./book-left-marks.ts";
import { picturesLeft } from "./book-left-pictures.ts";
import { stretchedPictures } from "./book-stretched.ts";
import { stalePivots } from "./book-stale-pivots.ts";
import { shiftedIn, stuckFormulas, type Sheets } from "./book-shifted.ts";
import { rebuiltFindings } from "./book-rebuilt.ts";
import { recastIn, valueOf } from "./book-recast.ts";
import { asWide, bookHolding, sheetsNow, textOf, type BookRead } from "./book-things.ts";
import { cellFindings, staleFindings, valueless, type Worked } from "./book-values.ts";
import { emptiedFormulas } from "./book-emptied.ts";
import { underMerged } from "./book-under-merged.ts";
import { unmerged } from "./book-unmerged.ts";
import { chartFindings } from "./charts-drawn.ts";
import { leadsNowhere, type Homes } from "./leads-nowhere.ts";
import { goneFrom, goneSaid, isNote, thingsSaid, type Finding, type Thing } from "./things.ts";
import { overInBook } from "./written-over.ts";

const oneSpaced = (t: string): string => t.replace(/\s+/gu, " ").trim();

/**
 * The sheets of the old workbook that are none of the new one's, each one line for all it held; and of one made into a
 * sheet that is new there, the notes, comments and sentences whose words stand nowhere now, in a cell or a note.
 */
function sheetsGone(was: BookRead, now: BookRead, still: ReadonlyMap<SheetModel, SheetModel>): Thing[] {
  const stayed = new Set(still.values());
  const fresh = now.model.sheets.filter((x) => !stayed.has(x));
  const away = was.model.sheets.filter((s) => !still.has(s) && s.used !== null);
  const recast = away.filter((s) => fresh.some((x) => recastIn(s, x)));
  const homes = new Map(recast.map((s) => [`sheet "${s.name}"`, `sheet "${s.name}" as it was`]));
  const lost = recast.every((s) => s.notes.length === 0) ? [] : goneFrom(bookHolding(was), bookHolding(now), { cutToo: true, notesByWords: true }).filter((t) => isNote(t) && homes.has(t.home));
  const inCells = (): string[] => now.model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).map((c) => oneSpaced(textOf(c)))));
  const cells = lost.length === 0 ? [] : inCells();
  const texts = (): string[] => [...inCells(), ...now.model.sheets.flatMap((s) => s.notes.map((n) => n.text))];
  return [
    ...away.filter((s) => !recast.includes(s)).map((s): Thing => ({ kind: "sheet", home: "the workbook", same: s.name, words: s.name, place: "", beside: [] })),
    ...lost.filter((t) => !cells.some((c) => c.includes(oneSpaced(t.words)))).map((t) => ({ ...t, home: homes.get(t.home) ?? t.home })),
    ...recast.flatMap((s) => lostSentences(s, homes.get(`sheet "${s.name}"`) ?? s.name, texts)),
  ];
}

/**
 * The comments that a library kept as notes only: Excel stores a comment people answer a second time, as a note for
 * older programs with words of its own before the comment's, and openpyxl and LibreOffice save that one alone.
 */
function madeNotes(lost: readonly Thing[], now: BookRead, still: ReadonlyMap<SheetModel, SheetModel>): Thing[] {
  const plain = (s: SheetModel): string[] => s.notes.filter((n) => !n.threaded).map((n) => oneSpaced(n.text));
  const notes = new Map<string, string[]>(
    [...still].map(([s, to]) => {
      const had = new Set(plain(s));
      return [`sheet "${s.name}"`, plain(to).filter((n) => !had.has(n))] as const;
    }),
  );
  return lost.filter((t) => t.kind === "comment" && oneSpaced(t.words) !== "" && notes.get(t.home)?.some((n) => n.includes(oneSpaced(t.words))) === true);
}

const notesSaid = (made: readonly Thing[]): Finding[] =>
  [...Map.groupBy(made, (t) => t.home)].map(([at, ts]) => ({
    ...{ key: `notes ${at}`, at, rank: 2, fix: "" },
    seen: `${thingsSaid("comment", ts)} ${ts.length === 1 ? "is a plain note" : "are plain notes"} now, with Excel's words on threaded comments before ${ts.length === 1 ? "its" : "their"} own, and nobody can reply to ${ts.length === 1 ? "it" : "them"}`,
  }));

const valuesOf = (s: SheetModel): ReadonlySet<string> => new Set(s.cells.rowNumbers().flatMap((r) => s.cells.row(r).map(valueOf)));
/** So many values of a column, and this share of them, say that it stands in a sheet, wherever that has it now. */
const FEW = 5;
const MOST = 0.8;
function standsIn(s: SheetModel, col: number, to: ReadonlySet<string>): boolean {
  const own = [...new Set(s.cells.rowNumbers().flatMap((r) => s.cells.get(r, col) ?? []).map(valueOf))].filter((v) => v !== "");
  return own.length >= FEW && own.filter((v) => to.has(v)).length >= own.length * MOST;
}

/** Whether a note or a link hung on a cell of a column that was taken out, and went with it. */
function wentWithColumn(t: Thing, { now, cols }: Sheets): boolean {
  const [col] = t.seat?.edges ?? [];
  const [s, to] = [...now].find(([old]) => t.home === `sheet "${old.name}"`) ?? [];
  if (col === undefined || s === undefined || to === undefined || !(isNote(t) || t.kind === "link")) return false;
  const is = cols(s).now.get(col);
  if (is === undefined) return !standsIn(s, col, valuesOf(to));
  const holds = (x: SheetModel, c: number): boolean => x.cells.rowNumbers().some((r) => isFilled(x.cells.get(r, c)));
  return holds(s, col) && !holds(to, is);
}

/** Whether a note's words stand in a cell now, as in the column that a list made anew has for them. */
const inACell = (t: Thing, now: BookRead): boolean => {
  const words = oneSpaced(t.words).toLowerCase();
  return isNote(t) && words !== "" && now.model.sheets.some((s) => [...valuesOf(s)].some((v) => v.includes(words)));
};

/** A note that says itself when it is to go: "Remove after the haul-out", "Delete this note once the tin is in". */
const TO_GO = /\b(?:remove|delete|take out) (?:this (?:note|comment)\b|(?:it )?(?:next|after|once|when|before)\b)/iu;

/** How many of an area's cells others hold, no two of which share one. */
const shared = (a: Area, others: readonly Area[]): number =>
  others.reduce((n, o) => n + Math.max(0, Math.min(a.bottom, o.bottom) - Math.max(a.top, o.top) + 1) * Math.max(0, Math.min(a.right, o.right) - Math.max(a.left, o.left) + 1), 0);
/** Whether each cell of a drop-down list that went has another one now, as where a person gave them the choices of the cells beside. */
function offersOthers(t: Thing, x: Sheets): boolean {
  const [, to] = [...x.now].find(([s]) => t.home === `sheet "${s.name}"`) ?? [];
  const lists = (to?.validations ?? []).filter((v) => v.type === "list").flatMap((v) => v.at);
  return t.kind === "drop-down" && lists.length > 0 && (t.cells ?? []).every((a) => shared(a, lists) >= shared(a, [a]));
}

function gone(was: BookRead, now: BookRead, x: Sheets, joined: boolean): Finding[] {
  const still = x.now;
  const oldName = new Map([...still].map(([a, b]) => [b, a.name] as const));
  const homes = new Set([...still.keys()].map((s) => `sheet "${s.name}"`));
  const lost = goneFrom(bookHolding(was), bookHolding(now, (s) => oldName.get(s) ?? s.name));
  const made = new Set(madeNotes(lost, now, still));
  const wide = new Set([...still].flatMap(([s, to]) => (asWide(s, to) ? [`sheet "${s.name}"`] : [])));
  const left = lost.filter((t) => !made.has(t) && !wentWithColumn(t, x) && !inACell(t, now) && !(isNote(t) && TO_GO.test(t.words)) && !offersOthers(t, x) && !(t.kind === "widths" && wide.has(t.home)) && (homes.has(t.home) || !t.home.startsWith('sheet "')));
  // Told under the name the sheet has now, which is the one a reader finds.
  const names = new Map<string, string>([...still].map(([s, to]) => [`sheet "${s.name}"`, `sheet "${to.name}"`]));
  const named = (ts: readonly Thing[]): Thing[] => ts.map((t) => ({ ...t, home: names.get(t.home) ?? t.home }));
  return [...goneSaid([...sheetsGone(was, now, still), ...named(left)], joined), ...notesSaid(named([...made]))];
}

/** A chart's reference, "Costs!$B$5:$B$9", as the old workbook's sheet and area; null for one that names no cells of it. */
const reader = (m: WorkbookModel) => (ref: string): { readonly on: SheetModel; readonly area: Area } | null => {
  const p = parseA1(ref.replace(/\$/gu, ""));
  const on = p.ok ? m.sheets.find((s) => s.name === p.sheet) : undefined;
  return !p.ok || on === undefined ? null : { on, area: p.range };
};

/** The parts that draw a sheet's notes with names they do not declare, which Excel for Mac was seen to stop at. */
const undeclared = ({ doc, model }: BookRead): Finding[] =>
  mends(doc, model.sheets.flatMap((s) => s.part ?? []))
    .filter(({ part }) => /\.vml$/iu.test(part))
    .map(({ part }) => refused(`names ${part}`, "the notes of a sheet", `${part.slice(1)}, which draws them, uses names it does not declare`, "Open it with ao and save it with any change, which puts that right"));

function standing(r: BookRead): Finding[] {
  const all = sheetPackageStatements(r.doc, r.model);
  return [...refusedIn(r), ...refusedLists(r, all), ...columnsTwice(r), ...undeclared(r), ...missedIn(r, all)];
}
const homes = ({ doc, model }: BookRead): Homes => ({
  doc,
  homes: new Map([...model.sheets.flatMap((s) => (s.part === null ? [] : [[s.part, `sheet "${s.name}"`] as const])), [mainDocumentPart(doc), "the workbook"]]),
});

/** What keeps the workbook from opening, and what it names and does not hold, but for what the old one had too. */
function opensFindings(was: BookRead | null, now: BookRead): Finding[] {
  const stand = standing(now);
  const had = new Set(was === null || stand.length === 0 ? [] : standing(was).map((f) => f.key));
  return [...stand.filter((f) => !had.has(f.key)), ...leadsNowhere(was === null ? null : homes(was), homes(now))];
}

export interface BookChange {
  readonly findings: readonly Finding[];
  /** The change as the edits that would make it, for the checks a save makes of its own. */
  readonly edits: readonly SheetEdit[];
}

/** Of a sheet with no old one. */
const NO_ROWS: LineMap = { now: new Map(), moved: false };

/** The old workbook's sheets, rows and columns, each with where it is now. */
function placesNow(was: BookRead, now: BookRead): Sheets {
  const still = sheetsNow(was.model, now.model);
  const each = <M extends LineMap>(find: (s: SheetModel, to: SheetModel) => M): ((s: SheetModel) => M) => {
    const maps = new Map<SheetModel, M>();
    return (s) => {
      const had = maps.get(s) ?? find(s, still.get(s) ?? s);
      maps.set(s, had);
      return had;
    };
  };
  const rows = each(rowsNow);
  const cols = each((s, to) => colsNow(s, to, rows(s)));
  return { was: was.model, now: still, rows, cols };
}

/** The formulas that stayed as they were while the cells they read moved. */
export const stuckCells = (was: BookRead, now: BookRead): ReadonlySet<CellModel> => stuckFormulas(placesNow(was, now));

/** Whether a cell shows words, a figure or a day. */
const sortIn = ({ styles }: WorkbookModel) => (c: CellModel): "text" | "number" | "date" => {
  if ((c.formula === null ? c.input : c.cached)?.kind !== "number") return "text";
  return formatKind(styles.xf(c.xf)?.code ?? "General") === "date" ? "date" : "number";
};

/** `was`: the workbook as it was; `joined`: one of several that `now` was joined from. */
export function bookChange(was: BookRead, now: BookRead, joined = false): BookChange {
  const x = placesNow(was, now);
  const { now: still, rows, cols } = x;
  const stayed = new Set(still.values());
  // One of several documents gives the joined one its look.
  const rebuilt = joined ? [] : rebuiltFindings(was, now, x);
  return {
    findings: [
      ...opensFindings(was, now),
      ...lostSheets(was.model, now.model, still),
      ...shiftedIn(x, reader(was.model)),
      ...underMerged(x, now.model),
      ...(joined ? [] : [...leftMarks(x, now.model), ...picturesLeft(x, was, now), ...stretchedPictures(x, was, now), ...stalePivots(x, was, now)]),
      ...settingsLeft(x),
      ...gone(was, now, x, joined),
      ...rebuilt,
      ...(joined || rebuilt.length > 0 ? [] : unmerged(x, now.model)),
      ...(joined ? [] : leftInBook(was, now)),
      ...(joined ? [] : overInBook(was.model, now.model)),
      ...chartFindings(was.doc, now.doc),
      ...cellFindings(x, now.model),
      ...emptiedFormulas(x, now.model),
      ...[...still].flatMap(([s, to]) => (s.kind === "worksheet" ? blankFindings(to, now.model.sheets, rows(s), sortIn(now.model)) : [])),
    ],
    edits: [
      ...[...still].flatMap(([s, to]) => (s.kind === "worksheet" ? editsOf(s, to, rows(s), cols(s)) : [])),
      ...now.model.sheets.flatMap((s) => (s.kind === "worksheet" && !stayed.has(s) ? editsOf(null, s, NO_ROWS) : [])),
    ],
  };
}

/** A workbook with no old one to go by: what is wrong in itself, as though all of it had just been written. */
export const bookAlone = (now: BookRead): BookChange => ({
  findings: [...opensFindings(null, now), ...lostSheets(null, now.model, new Map())],
  edits: now.model.sheets.flatMap((s) => (s.kind === "worksheet" ? editsOf(null, s, NO_ROWS) : [])),
});

/** `worked`: the formulas whose stored value is not the engine's (calc/stale.ts), `ran` whether it came to an end, `isRound` whether some read themselves. `was`: null where no old workbook is known. */
export const bookWorked = (was: BookRead | null, now: BookRead, worked: readonly Worked[], ran: boolean, isRound = false): Finding[] => {
  const [old, model] = [was?.model ?? null, now.model];
  return [...staleFindings(old, model, worked), ...valueless(old, model, ran ? worked : null, isRound)];
};
