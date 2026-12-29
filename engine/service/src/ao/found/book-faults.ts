// What of a finished workbook a person does not see whole, or sees an error for: cells that show an error or ###, text
// cut off by the next cell, by merged cells or by a row too low for it, text under a chart, a note longer than its box;
// and formulas with no value stored, which a preview shows empty. Of a workbook as it was, only what is new since.
import { formatA1, type Area, type CellAt } from "@agentic-office/types";
import type { BookRead } from "../check/index.ts";
import { cellNeed, cutOf, isFilled, narrowColumns, shownText, standInOf } from "../../core/regions/index.ts";
import { lowTexts, type LowText } from "../../core/sheet-ops/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "../xlsx/areas.ts";
import { cutAmong, cutSaid, hashRows, hashSaid, isGapAmongValues, mergeCuts, mergeSaid, unvalued, type NotWhole } from "../xlsx/index.ts";
import { chartsOverWords } from "./book-charts.ts";
import { newSince, type Fault, type Stands } from "./fault.ts";
import { errorIn, surely, widthOf } from "./left-faults.ts";
import { shortNotes, type ShortNote } from "./note-boxes.ts";
import { WORKBOOK } from "./where.ts";

/** Places named one by one; past this many they are counted. */
const NAMED = 3;
const one = ({ row, col }: { readonly row: number; readonly col: number }): Area => ({ top: row, bottom: row, left: col, right: col });
const a1 = (at: { readonly row: number; readonly col: number }): string => formatA1(one(at), null);
const upper = (t: string): string => t.charAt(0).toUpperCase() + t.slice(1);
const listed = (xs: readonly string[], more: number): string => (more > 0 ? `${xs.join(", ")} and ${more} more` : xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);

/** `sheet "Costs", C3 to C9 and D4`; past a few places the other cells are counted. */
function cellsOn(sheet: SheetModel, cells: readonly CellAt[]): string {
  const areas = areasOf(cells);
  const more = areas.slice(NAMED).reduce((n, a) => n + (a.bottom - a.top + 1) * (a.right - a.left + 1), 0);
  return `sheet "${sheet.name}", ${listed(areas.slice(0, NAMED).map((a) => formatA1(a, null).replace(":", " to ")), more)}`;
}

type Kind = "error" | "hashes" | "cut" | "merged" | "low" | "note";
/** One cell with one of these on it. */
interface Spot extends Stands {
  readonly kind: Kind;
  readonly sheet: SheetModel;
  readonly at: CellAt;
  readonly cell?: CellModel;
  readonly low?: LowText;
  readonly note?: ShortNote;
}

/** The cells of a sheet, of those that show, with something on them that a person does not see whole. */
function spotsOn({ doc, model }: BookRead, sheet: SheetModel): Spot[] {
  if (sheet.kind !== "worksheet" || sheet.state !== "visible") return [];
  const words = (c: CellModel): string => shownText(c, model).shown;
  const spot = (kind: Kind, at: CellAt, what: string, more: Partial<Spot> = {}): Spot => ({ kind, sheet, at, sign: `${kind} ${what}`, place: `${kind} ${sheet.name}!${a1(at)}`, ...more });
  const isSeen = ({ row, col }: CellAt): boolean => sheet.rows.get(row)?.hidden !== true && sheet.cols.get(col)?.hidden !== true;
  const errors = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).flatMap((c) => (c.cached?.kind === "error" && !isGapAmongValues(c, c.cached.e) ? [spot("error", c.at, `${c.cached.e} ${c.formula?.relative ?? ""}`, { cell: c })] : [])));
  const narrow = narrowColumns(model, sheet).flatMap(({ col, cells, cut }): Spot[] => {
    const isSure = (c: CellModel, need: number): boolean => surely(standInOf(model, c.xf), need, widthOf(sheet, col));
    const inRows = (rows: readonly number[]): CellModel[] => rows.flatMap((r) => sheet.cells.get(r, col) ?? []);
    const hashes = cells === 0 ? [] : inRows(hashRows(model, sheet, col)).filter((c) => isSure(c, cellNeed(model, sheet, c)?.need ?? 0));
    const texts = cut === 0 ? [] : inRows(sheet.cells.rowNumbers()).filter((c) => isSure(c, cutOf(model, sheet, c)?.need ?? -1) && cutOf(model, sheet, c) !== null);
    return [...hashes.map((c) => spot("hashes", c.at, c.formula?.relative ?? words(c), { cell: c })), ...texts.map((c) => spot("cut", c.at, words(c), { cell: c }))];
  });
  return [
    ...errors,
    ...narrow,
    ...mergeCuts(model, sheet).filter((x) => surely(x.standIn, x.need, x.width)).map((x) => spot("merged", x.cell.at, words(x.cell))),
    ...lowTexts(model, sheet).map((low) => spot("low", low.cell.at, words(low.cell), { low })),
    ...shortNotes(doc, sheet).map((note) => spot("note", note.note.at, note.note.text, { note })),
  ].filter((s) => isSeen(s.at));
}

type Said = Pick<Fault, "at" | "seen" | "fix">;
const wholeSaid = (sheet: SheetModel, { cells, seen, how }: NotWhole): Said => ({ at: `sheet "${sheet.name}", ${cells}`, seen, fix: upper(how) });

/** The cells one formula reads by itself, each with its address. */
const readBy = (model: WorkbookModel, c: CellModel | undefined): { readonly at: string; readonly cell: CellModel | undefined }[] =>
  (c?.formula?.refs ?? []).flatMap((r) => {
    if (r.kind !== "cell") return [];
    const sheet = model.sheets.find((s) => s.key === (r.sheet ?? c?.at.sheet));
    return sheet === undefined ? [] : [{ at: formatA1(one({ row: r.range.top, col: r.range.left }), sheet.name), cell: sheet.cells.get(r.range.top, r.range.left) }];
  });

/** The cells of a sheet that show one error: first the one that the others may have it from, with what gives it that. */
function errorsSaid(model: WorkbookModel, sheet: SheetModel, spots: readonly Spot[]): Said[] {
  const cells = spots.flatMap((s) => s.cell ?? []);
  const isError = (c: CellModel | undefined): boolean => c?.cached?.kind === "error";
  const first = cells.find((c) => c.formula !== null && !readBy(model, c).some((r) => isError(r.cell))) ?? cells[0];
  const [reads, error] = [readBy(model, first), first?.cached?.kind === "error" ? first.cached.e : ""];
  const cause = reads.find((r) => isError(r.cell)) ?? reads.find(({ cell }) => (error === "#DIV/0!" ? !isFilled(cell) : error === "#VALUE!" && cell?.formula === null && cell.input.kind === "text"));
  const said = errorIn(model, sheet, [...new Set([first, ...cells])].flatMap((c) => (c === undefined ? [] : [a1(c.at)])), cause?.at ?? "");
  return said === null ? [] : [{ at: said.at, seen: said.seen, fix: said.fix }];
}

/** Heights that are named; past this many the rest are left to Excel. */
const HEIGHTS = 6;
function lowSaid(sheet: SheetModel, spots: readonly Spot[]): Said[] {
  const low = spots.flatMap((s) => s.low ?? []);
  const [first] = low;
  if (first === undefined) return [];
  const [alone, rows] = [low.length === 1, new Map<number, number>()];
  for (const l of low) rows.set(l.row, Math.max(rows.get(l.row) ?? 0, l.to));
  const how = first.lines === 1 ? "is cut through" : first.shown === 0 ? `is cut through in its first of ${first.lines} lines` : `shows ${first.shown} of its ${first.lines} lines`;
  const seen = first.unfitted ? `Excel fits no row to merged cells, and shows ${first.shown} of the ${first.lines} lines` : `${alone ? "its row is" : "their rows are"} too low for the text, which ${how}`;
  const high = [...rows].slice(0, HEIGHTS).map(([row, to], k) => `row ${row} ${to}${k === 0 ? " points high" : ""}`);
  const fits = low.some((l) => l.unfitted || sheet.merges.some((m) => m.top === l.cell.at.row && m.left === l.cell.at.col)) ? "" : `, or take the ${alone ? "height" : "heights"} off, so that Excel fits ${alone ? "it" : "them"}`;
  return [{ at: cellsOn(sheet, low.map((l) => l.cell.at)), seen: `${seen}${alone ? "" : " in the first"}`, fix: `Make ${listed(high, rows.size - HEIGHTS)}${fits}` }];
}

function notesSaid(sheet: SheetModel, spots: readonly Spot[]): Said[] {
  const [first] = spots;
  if (first?.note === undefined) return [];
  const [{ box, holds }, alone] = [first.note, spots.length === 1];
  return [
    {
      at: cellsOn(sheet, spots.map((s) => s.at)),
      seen: `the ${alone ? "note's" : "notes'"} box of ${Math.round(box.width)} by ${Math.round(box.height)} pixels ends before ${alone ? "its" : "their"} words do`,
      fix: `Give ${alone ? "it" : "each"} a box that holds ${alone ? "it" : "its note"} (openpyxl, before the save${alone ? "" : `, for ${a1(first.at)}`}: comment.width, comment.height = ${holds.width}, ${holds.height})`,
    },
  ];
}

/** What is said of the spots of one kind on one sheet. */
function kindSaid(model: WorkbookModel, sheet: SheetModel, kind: Kind, spots: readonly Spot[]): Said[] {
  const cells = spots.map((s) => s.at);
  if (kind === "error") return [...Map.groupBy(spots, (s) => (s.cell?.cached?.kind === "error" ? s.cell.cached.e : "")).values()].flatMap((alike) => errorsSaid(model, sheet, alike));
  if (kind === "hashes") return [...Map.groupBy(cells, (c) => c.col)].map(([col, on]) => wholeSaid(sheet, hashSaid(model, sheet, col, on.map((c) => c.row), WORKBOOK)));
  if (kind === "cut") return cutAmong(model, sheet, cells).map((c) => wholeSaid(sheet, cutSaid(c, WORKBOOK)));
  if (kind === "merged") return mergeCuts(model, sheet).filter((x) => cells.some((c) => a1(c) === a1(x.cell.at))).map((x) => wholeSaid(sheet, mergeSaid(model, x, WORKBOOK)));
  if (kind === "low") return [...Map.groupBy(spots, (s) => s.low?.unfitted).values()].flatMap((alike) => lowSaid(sheet, alike));
  return notesSaid(sheet, spots);
}

const chartFaults = (book: BookRead): Fault[] =>
  book.model.sheets.filter((s) => s.state === "visible").flatMap((s) => chartsOverWords(book, s).map(({ at, what, seen, fix, chart }) => ({ at, seen, fix, sign: `${what} ${s.name} ${chart.title ?? ""}`, place: `${what} ${s.name} ${chart.n}` })));

/** The formulas with no value stored, where the workbook as it was had fewer, and some that held one. */
function valueless(now: WorkbookModel, was: WorkbookModel | null): Fault[] {
  const [{ count, of, areas }, had] = [unvalued(now), was === null ? null : unvalued(was)];
  if (count <= (had?.count ?? 0) || (had !== null && had.count > 0 && had.count === had.of)) return [];
  const how = count < of ? `${count} of ${of} formulas hold no stored value` : of === 1 ? "the workbook's one formula holds no stored value" : `none of the ${of} formulas holds a stored value`;
  return [
    {
      at: `the workbook, ${listed(areas.slice(0, NAMED), areas.length - NAMED)}`,
      seen: `${how}: a preview, a phone or a program that does not calculate shows ${count === 1 ? "it" : "them"} empty, until Excel has saved the file`,
      fix: "Run ao check on it with --values, which works them out and stores them",
      ...{ sign: "no values", place: "no values" },
    },
  ];
}

/** `was`: the workbook as it was, null for none. */
export function bookFaults(now: BookRead, was: BookRead | null): Fault[] {
  const all = (b: BookRead): Spot[] => b.model.sheets.flatMap((s) => spotsOn(b, s));
  const [spots, charts] = [all(now), chartFaults(now)];
  const fresh = was === null || spots.length === 0 ? spots : newSince(spots, all(was));
  const onCells = [...Map.groupBy(fresh, (s) => s.sheet)].flatMap(([sheet, on]) =>
    [...Map.groupBy(on, (s) => s.kind)].flatMap(([kind, alike]) => kindSaid(now.model, sheet, kind, alike).map((s) => ({ ...s, sign: `${kind} ${s.at}`, place: `${kind} ${s.at}` }))),
  );
  return [...onCells, ...(was === null || charts.length === 0 ? charts : newSince(charts, chartFaults(was))), ...valueless(now.model, was?.model ?? null)];
}
