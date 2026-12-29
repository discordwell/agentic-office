// A workbook's faults a person would send it back for, of those a save made and those the saves before it made that it
// left standing (still-faults.ts), in the words that hand them over: a cell that shows an error, figures shown as ###,
// text the save wrote cut off, new rows a total leaves out, a total counted
// with the rows it adds, a table's new column headed Column1, a chart over filled cells, text that can hardly be read. A
// save's checks see what that save wrote; a fault of an earlier one is looked at again in its own cells, so that it is
// said as it is now, and no more once it is gone. Left to the receipts: how the sheets print, dates with no source, a
// result of 0, an empty cell, and every width measured by a stand-in for a face that is not here, but for a clear loss.
import {
  type ChartTexts,
  chartTextsAt,
  chartTextsNew,
  cutAmong,
  cutLine,
  cutSaid,
  editsBySheet,
  faintAmong,
  faintLine,
  faintStyled,
  hashFresh,
  hashLine,
  hashRows,
  hashSaid,
  mergeCuts,
  mergeCutsNew,
  mergeLine,
  mergeSaid,
  isGapAmongValues,
  leftOutLine,
  lostRow,
  newTableTotals,
  nowNamed,
  rowsLeftOut,
  stateIn,
  tableTotals,
  totalLine,
  unnamedColumns,
  unnamedLine,
  unnamedSaid,
  writtenCells,
  type SheetEdit,
  type StateStands,
} from "../xlsx/index.ts";
import { knownForm, unknownIn } from "../../core/calc/index.ts";
import { cellNeed, isFilled, narrowColumns, standInOf, type StandIn } from "../../core/regions/index.ts";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { StillFault, Watch } from "./still-fault.ts";
import { FOLDER, WORKBOOK, type Where } from "./where.ts";
import { chartCovers, chartLine, chartsPlaced, chartTextsFault, chartTextsLine, type PlacedChart } from "./charts-over.ts";
import { type Sent, sheetPath } from "../../folder/xlsx/index.ts";
import { keptLost, lostIn, lostSaid, type Lost } from "./lost-rows-said.ts";

/** Under this contrast to 1 text can hardly be read; the receipt names every one under 4.5. */
const UNREAD = 3;
/** Cells named one by one; past this many they are counted. */
const NAMED = 3;
/** How much wider than its column a text must be to be cut for certain, where its widths are a stand-in's. */
const CLEAR = 1.1;

const a1 = (c: { readonly row: number; readonly col: number }): string =>
  formatA1({ top: c.row, bottom: c.row, left: c.col, right: c.col }, null);
const some = (ats: readonly string[]): string =>
  `${ats.slice(0, NAMED).join(", ")}${ats.length > NAMED ? ` and ${ats.length - NAMED} more` : ""}`;
const upper = (t: string): string => t.charAt(0).toUpperCase() + t.slice(1);

function cellsOf(sheet: SheetModel, ats: readonly string[]): CellModel[] {
  return ats.flatMap((at) => {
    const p = parseA1(at);
    return p.ok ? (sheet.cells.get(p.range.top, p.range.left) ?? []) : [];
  });
}

/** Where a fault was found, with its words where they cannot be worked out again. */
interface Found extends Watch {
  readonly said?: Pick<StillFault, "at" | "seen" | "fix">;
  /** The receipt's line on it, where this save made it. */
  readonly line?: string | undefined;
}
/** A fault as it stands in the file now, from where it was found, with the others found; null once it is gone. */
type Look = (model: WorkbookModel, sheet: SheetModel, w: Found, where: Where, all: readonly Found[]) => Omit<StillFault, "key" | "named" | "line" | "watch"> & { readonly cells: readonly string[] } | null;

export const widthOf = (sheet: SheetModel, col: number): number => sheet.cols.get(col)?.size ?? sheet.defaultWidth;
/** Whether what needs `need` is wider than a width whatever the face, where `by` stands in for its own. */
export const surely = (by: StandIn | null, need: number, width: number): boolean => by === null || (by.known && need >= width * CLEAR);

const LONG = 40;
const cutText = (t: string): string => (t.length > LONG ? `${t.slice(0, LONG - 1).trimEnd()}…` : t);

/** Why a cell shows an error, ", as Sheet1!E2 is empty" or holds a text, and that cell to fill; the cell it has it from; its cause's words where it is another. */
function whyError(model: WorkbookModel, cause: string): { readonly why: string; readonly fill: string; readonly from?: CellModel } {
  const p = parseA1(cause);
  const sheet = p.ok ? model.sheets.find((s) => s.name === p.sheet) : undefined;
  const cell = sheet === undefined || !p.ok ? undefined : sheet.cells.get(p.range.top, p.range.left);
  if (sheet !== undefined && !isFilled(cell)) return { why: `, as ${cause} is empty`, fill: `fill ${cause}, or ` };
  if (cell?.formula === null && cell.input.kind === "text") return { why: `, as ${cause} holds "${cutText(cell.input.s)}", which is no number`, fill: `write a number in ${cause}, or ` };
  if (cell?.cached?.kind === "error") return { why: `, as ${cause} does, which it reads`, fill: "", from: cell };
  return { why: cause === "" ? "" : `: ${cause}`, fill: "" };
}

const LOOKS: Readonly<Record<string, Look>> = {
  error: (model, sheet, w, where) => {
    const cells = cellsOf(sheet, w.cells).filter((c) => c.cached?.kind === "error");
    const [first] = cells;
    if (first === undefined || first.cached?.kind !== "error") return null;
    const ats = cells.map((c) => a1(c.at));
    const reckoned = cells.find((c) => c.formula !== null);
    const { why, fill, from } = whyError(model, w.found);
    // An error typed as a value, as a script writes one that it read, has no formula to mend.
    const typed = cells.every((c) => c.formula === null && c.role === "own");
    const formula = `mend the formula of ${reckoned === undefined ? (ats[0] ?? "") : `${a1(reckoned.at)}, \`=${reckoned.formula?.stored ?? ""}\``}`;
    const unknown = first.cached.e === "#NAME?" ? cells.flatMap((c) => (c.formula === null ? [] : unknownIn(c.formula.stored))) : [];
    if (unknown.length > 0 && reckoned?.formula != null)
      return {
        ...{ at: `sheet "${sheet.name}", ${some(ats)}`, rank: 1, cells: ats },
        seen: `${ats.length === 1 ? "shows" : "show"} #NAME? in place of a value, as the program that saved the file does not know ${some([...new Set(unknown)])}`,
        fix: upper(`${where.sheet(sheet.name)}write \`=${knownForm(reckoned.formula.stored)}\` in ${a1(reckoned.at)} again after its last save by LibreOffice, or a formula with functions that LibreOffice knows`),
      };
    const mend = typed ? `write in ${ats[0] ?? ""} what it is to show, or empty it` : formula;
    const source = from?.formula == null ? `write in ${w.found} what it is to show` : `mend the formula of ${w.found}, \`=${from.formula.stored}\``;
    const home = from === undefined ? sheet : (model.sheets.find((s) => s.key === from.at.sheet) ?? sheet);
    return {
      at: `sheet "${sheet.name}", ${some(ats)}`,
      seen: `${ats.length === 1 ? "shows" : "show"} ${first.cached.e} in place of a value${why.replace(/it reads$/u, ats.length === 1 ? "it reads" : "they read")}`,
      fix: upper(`${where.sheet(home.name)}${from === undefined ? `${fill}${mend}` : `${source}${where.stood}`}`),
      rank: 1,
      cells: ats,
    };
  },
  "not found": (_, sheet, w, where) => {
    const all = lostIn(w.found).filter((l) => cellsOf(sheet, [l.at])[0]?.cached?.kind === "error");
    const [first] = cellsOf(sheet, all.map((l) => l.at));
    if (first?.cached?.kind !== "error") return null;
    return { ...lostSaid(all, sheet.name, first.cached.e, where), rank: 1, cells: all.map((l) => l.at) };
  },
  hashes: (model, sheet, w, where) => {
    const cells = cellsOf(sheet, w.cells);
    const col = cells[0]?.at.col;
    if (col === undefined) return null;
    const now = new Set(hashRows(model, sheet, col));
    const rows = cells
      .filter((c) => now.has(c.at.row) && surely(standInOf(model, c.xf), cellNeed(model, sheet, c)?.need ?? 0, widthOf(sheet, col)))
      .map((c) => c.at.row);
    if (rows.length === 0) return null;
    const { cells: named, seen, how } = hashSaid(model, sheet, col, rows, where);
    return { at: `sheet "${sheet.name}", ${named}`, seen, fix: upper(how), rank: 1, cells: rows.map((row) => a1({ row, col })) };
  },
  cut: (model, sheet, w, where, all) => {
    const told = all.flatMap((o) => (o.kind === "cut" && o.sheet === w.sheet ? cellsOf(sheet, o.cells).map((c) => c.at) : []));
    const [cut] = cutAmong(model, sheet, cellsOf(sheet, w.cells).map((c) => c.at), told).filter((c) =>
      surely(c.standIn, c.need, widthOf(sheet, c.col)),
    );
    if (cut === undefined) return null;
    const { cells: named, seen, how } = cutSaid(cut, where);
    const ats = cut.rows.map((row) => a1({ row, col: cut.col }));
    return { at: `sheet "${sheet.name}", ${named}`, seen, fix: upper(how), rank: 1, cells: ats };
  },
  merged: (model, sheet, w, where) => {
    const x = mergeCuts(model, sheet).find((c) => a1(c.cell.at) === w.cells[0] && surely(c.standIn, c.need, c.width));
    if (x === undefined) return null;
    const { cells: named, seen, how } = mergeSaid(model, x, where);
    return { at: `sheet "${sheet.name}", ${named}`, seen, fix: upper(how), rank: 1, cells: w.cells };
  },
  "left out": (_, sheet, w) =>
    w.said === undefined || textsOf(cellsOf(sheet, w.cells)) !== w.found ? null : { ...w.said, rank: 1, cells: w.cells },
  state: (model, sheet, w) => {
    const [first] = cellsOf(sheet, w.cells);
    const same = first !== undefined && stateIn(model, sheet, first.at.row, first.at.col) === w.found;
    return w.said === undefined || !same ? null : { ...w.said, rank: 2, cells: w.cells };
  },
  chart: (_, sheet, w, where) => {
    const n = Number(w.cells[0]);
    const chart = sheet.charts.find((c) => c.n === n);
    const over = chartCovers(sheet, n);
    if (chart === undefined || over === null || (chart.title ?? "") !== w.found) return null;
    return {
      at: `sheet "${sheet.name}", chart ${n}${chart.title === null ? "" : ` "${chart.title}"`}`,
      seen: `it is drawn over ${over}`,
      fix: where.chart,
      rank: 1,
      cells: w.cells,
    };
  },
  "chart texts": (model, sheet, w) => {
    const n = Number(w.cells[0]);
    const x = chartTextsAt(model, sheet, n, w.found);
    if (x === null) return null;
    return { ...chartTextsFault(x), cells: w.cells };
  },
  "table total": (model, sheet, w) => {
    const x = tableTotals(model).find((y) => y.sheet === sheet && y.readers.length > 0 && y.cells.some((c) => w.cells.includes(c)));
    if (x === undefined) return null;
    return { at: `sheet "${sheet.name}", ${some(x.cells)}`, seen: x.seen, fix: upper(x.how), rank: 1, cells: x.cells };
  },
  unnamed: (_, sheet, w, where) => {
    const cells = cellsOf(sheet, w.cells).filter((c) => c.input.kind === "text" && /^Column\d+$/u.test(c.input.s));
    const [first] = cells;
    if (first?.input.kind !== "text") return null;
    const ats = cells.map((c) => a1(c.at));
    const { seen, how } = unnamedSaid({ sheet, table: w.found, cells: ats, name: first.input.s });
    return { at: `sheet "${sheet.name}", ${some(ats)}`, seen, fix: upper(`${where.sheet(sheet.name)}${how}`), rank: 3, cells: ats };
  },
  faint: (model, sheet, w, where) => {
    const [faint] = faintAmong(model, sheet, cellsOf(sheet, w.cells), UNREAD);
    if (faint === undefined) return null;
    const ats = faint.cells.map((c) => a1(c.at));
    return {
      at: `sheet "${sheet.name}", ${some(ats)}`,
      seen: `a reader can hardly see ${ats.length === 1 ? "its" : "their"} text, ${faint.font} on ${faint.fill}`,
      fix: `Give ${ats.length === 1 ? "it" : "them"} a font colour or fill that reads${where.look}`,
      rank: 2,
      cells: ats,
    };
  },
};

/** Cells of a sheet that show one error, `cause` the cell they have it from, "" for none known: what is seen and what to write, for a workbook with no folder. */
export const errorIn = (model: WorkbookModel, sheet: SheetModel, cells: readonly string[], cause: string): Pick<StillFault, "at" | "seen" | "fix"> | null =>
  LOOKS["error"]?.(model, sheet, { kind: "error", sheet: String(sheet.key), cells, found: cause }, WORKBOOK, []) ?? null;

/** What formulas say, one after another. */
const textsOf = (cells: readonly CellModel[]): string => cells.map((c) => c.formula?.stored ?? "").join("; ");

/** What changed a workbook: a save's calls, or a change made outside ao as the edits that would make it. */
export interface Made {
  readonly edits: readonly SheetEdit[];
  /** The cells that show an error now and did not, "Costs!D5", each with its cause where it is known. */
  readonly errors: readonly { readonly at: string; readonly error: string; readonly cause?: string | null | undefined }[];
  /** The charts put in or moved. */
  readonly charts: readonly PlacedChart[];
  /** The charts that read words among their figures and did not. */
  readonly texts: readonly ChartTexts[];
}

export const madeBy = (sent: Sent, before: WorkbookModel, after: WorkbookModel): Made => ({
  edits: [...new Set(sent.applied.flatMap((a) => a.edits))],
  errors: sent.applied.flatMap((a) => (a.result.recalc.ran ? a.result.recalc.newErrors : [])),
  charts: chartsPlaced(sent, before, after),
  texts: chartTextsNew(before, after),
});

export interface LeftIn {
  readonly before: WorkbookModel;
  readonly after: WorkbookModel;
  readonly made: Made;
  /** The states the save gave that stand in another state's colour. */
  readonly states: readonly StateStands[];
}

/** The receipt's line for cells whose state stands in another's colour. */
export const stateSaid = (x: StateStands): string =>
  `${sheetPath(x.sheet.name)}: ${some(x.cells)}: "${x.words}" ${x.seen}: ${x.fix}`;

/** Where this save's own faults are. */
function found({ before, after, made, states }: LeftIn): Found[] {
  const written = made.edits;
  const named = nowNamed(before, after);
  const of = editsBySheet(written, named);
  const at = (sheet: SheetModel, kind: string, cells: readonly string[], line: string | null, what = ""): Found => ({
    ...{ kind, sheet: String(sheet.key), cells, found: what, line: line ?? undefined },
  });
  const errors = made.errors.flatMap((e) => {
    const p = parseA1(e.at);
    const sheet = p.ok ? after.sheets.find((s) => s.name === p.sheet) : undefined;
    if (!p.ok || sheet === undefined) return [];
    const { top: row, left: col } = p.range;
    if (isGapAmongValues(sheet.cells.get(row, col), e.error)) return [];
    const lost = e.error === "#N/A" && e.cause === null ? lostRow(before, after, { sheet: sheet.key, row, col }) : null;
    return [{ ...e, sheet, cell: a1({ row, col }), lost }];
  });
  const alike = Map.groupBy(errors.filter((e) => e.lost === null), (e) => `${String(e.sheet.key)} ${e.error} ${e.cause ?? ""}`);
  const sought = Map.groupBy(errors.filter((e) => e.lost !== null), (e) => `${String(e.sheet.key)} ${String(e.lost?.row === null)}`);
  return [
    ...[...sought.values()].flatMap((es) => {
      const all = es.flatMap((e): Lost[] => (e.lost === null ? [] : [{ ...e.lost, at: e.cell }]));
      const [first] = es;
      return first === undefined ? [] : [at(first.sheet, "not found", all.map((l) => l.at), `${first.at} ${first.error} `, keptLost(all))];
    }),
    ...[...alike.values()].flatMap((es) => {
      const [first] = es;
      return first === undefined ? [] : [at(first.sheet, "error", [...new Set(es.map((e) => e.cell))], `${first.at} ${first.error} `, first.cause ?? "")];
    }),
    ...hashed(before, after).map(({ sheet, col, rows, line }) => at(sheet, "hashes", rows.map((row) => a1({ row, col })), line)),
    ...after.sheets.flatMap((s) =>
      cutAmong(after, s, writtenCells(of(s))).map((c) =>
        at(s, "cut", c.rows.map((row) => a1({ row, col: c.col })), cutLine(c)),
      ),
    ),
    ...mergeCutsNew(before, after).map((x) => at(x.sheet, "merged", [a1(x.cell.at)], mergeLine(after, x))),
    ...rowsLeftOut(before, after, written, named).flatMap((x): Found[] => {
      const [first] = x.formulas;
      if (first === undefined) return [];
      const cells = x.formulas.flatMap((f) => (f.sheet === first.sheet ? [f.cell] : []));
      const them = x.one ? "it" : "them";
      const seen = x.none ? `no total counts ${them}` : `a formula${x.formulas.every((f) => f.sheet === x.sheet) ? ` beside ${them}` : ""} leaves ${them} out`;
      const said = { at: `sheet "${x.sheet.name}", ${x.rows}`, seen, fix: upper(x.said) };
      return [{ ...at(first.sheet, "left out", cells.map((c) => a1(c.at)), leftOutLine(x), textsOf(cells)), said }];
    }),
    ...states.flatMap((x): Found[] => {
      const [first] = cellsOf(x.sheet, x.cells);
      if (first === undefined) return [];
      const said = { at: `sheet "${x.sheet.name}", ${some(x.cells)} "${x.words}"`, seen: x.seen, fix: upper(x.fix) };
      return [{ ...at(x.sheet, "state", x.cells, stateSaid(x), stateIn(after, x.sheet, first.at.row, first.at.col)), said }];
    }),
    ...made.charts.map((c) => at(c.sheet, "chart", [String(c.n)], chartLine(c), c.title ?? "")),
    ...made.texts.map((x) => at(x.sheet, "chart texts", [String(x.chart.n)], chartTextsLine(x), x.draws)),
    ...newTableTotals(before, after).map((t) => at(t.sheet, "table total", t.cells, totalLine(t))),
    ...unnamedColumns(before, after).map((u) => at(u.sheet, "unnamed", u.cells, unnamedLine(u), u.table)),
    ...faintStyled(before, after, written, UNREAD).map((f) => at(f.sheet, "faint", f.cells.map((c) => a1(c.at)), faintLine(f))),
  ];
}

interface Hashed {
  readonly sheet: SheetModel;
  readonly col: number;
  readonly rows: readonly number[];
  readonly line: string;
}
/** The columns with more cells that show ### than before the save, the rows of those, and the receipt's line on each. */
function hashed(before: WorkbookModel, after: WorkbookModel): Hashed[] {
  return after.sheets.flatMap((sheet) => {
    const old = before.sheets.find((s) => s.key === sheet.key);
    const was = new Map(old === undefined ? [] : narrowColumns(before, old).map((n) => [n.col, n.cells] as const));
    return (sheet.kind === "worksheet" ? narrowColumns(after, sheet) : [])
      .filter((n) => n.cells > (was.get(n.col) ?? 0))
      .map(({ col }) => {
        const had = old === undefined ? [] : hashRows(before, old, col);
        return { sheet, col, rows: hashFresh(after, sheet, col, had), line: hashLine(after, sheet, col, had) };
      });
  });
}

/** The faults to hand over of a workbook as a save left it: its own, and those the saves before it left that still stand. */
export function bookLeft(x: LeftIn, stood: readonly StillFault[], where: Where = FOLDER): StillFault[] {
  const out = new Map<string, StillFault>();
  const old = stood.flatMap((f): Found[] => (f.watch === undefined ? [] : [{ ...f.watch, said: f }]));
  const all = [...found(x), ...old];
  for (const w of all) {
    const sheet = x.after.sheets.find((s) => String(s.key) === w.sheet);
    const look = sheet === undefined ? null : (LOOKS[w.kind]?.(x.after, sheet, w, where, all) ?? null);
    if (look === null) continue;
    const { cells, at, seen, fix, rank } = look;
    const key = `${w.kind} ${w.sheet} ${cells[0] ?? ""}`;
    const watch = { kind: w.kind, sheet: w.sheet, cells, found: w.found };
    if (!out.has(key)) out.set(key, { ...{ key, at, seen, fix, rank, named: true, line: w.line }, watch });
  }
  return [...out.values()];
}
