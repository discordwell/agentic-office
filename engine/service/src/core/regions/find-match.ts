// What sheet.find matches: a cell's shown text, look-alikes folded and case ignored unless matchCase; one of several
// texts; a number; text inside a formula; an error; and the cells that depart. The sheets and columns a query
// searches, and what it cannot search.
import type { FindQuery, SheetFindInput, SheetRefusal } from "@agentic-office/contracts";
import { foldMap, sourceSpanOf } from "@agentic-office/contracts/fold";
import { columnNumber, parseA1, type RangeAt, type XfIndex } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/model.ts";
import type { Mark } from "./find-hits.ts";
import { isFilled, valueOf } from "./grid.ts";
import { regionsOf } from "./regions.ts";
import { shownText } from "./shown.ts";

export type FindKind =
  | "text"
  | "anyText"
  | "number"
  | "formula"
  | "error"
  | "departures"
  | "dependents"
  | "precedents";
export type FindRefusal =
  | Extract<SheetRefusal, { code: "sheet_not_found" | "address_malformed" | "column_not_found" }>
  | {
      readonly code: "invalid_input";
      readonly issues: readonly {
        readonly path: string;
        readonly problem: string;
        readonly expected: string;
        readonly didYouMean: string | null;
      }[];
    };

const KINDS: readonly FindKind[] = [
  "text",
  "anyText",
  "number",
  "formula",
  "error",
  "departures",
  "dependents",
  "precedents",
];

/** The query's one kind, or null when it names none or several. */
export function kindOf(q: FindQuery): FindKind | null {
  const given = KINDS.filter((k) => q[k] !== undefined && q[k] !== false);
  return given.length === 1 ? (given[0] ?? null) : null;
}

export interface Scope {
  readonly sheet: SheetModel;
  /** Columns to search, or null for every column. */
  readonly cols: ReadonlySet<number> | null;
}

/** The columns a `column` narrowing names on a sheet: a letter, or every region column with that header. */
function columnsNamed(model: WorkbookModel, sheet: SheetModel, column: string): Set<number> {
  if (/^[A-Za-z]{1,3}$/u.test(column)) return new Set([columnNumber(column)]);
  const want = column.trim().toLowerCase();
  const out = new Set<number>();
  for (const r of regionsOf(sheet, model))
    for (const p of r.columns) if (p.header?.toLowerCase() === want) out.add(p.col);
  return out;
}

export function scopeOf(
  model: WorkbookModel,
  input: SheetFindInput,
): { ok: true; sheets: Scope[] } | { ok: false; refusal: FindRefusal } {
  const named = input.sheet?.toLowerCase();
  const sheets =
    named === undefined ? model.sheets : model.sheets.filter((s) => s.name.toLowerCase() === named);
  if (sheets.length === 0)
    return {
      ok: false,
      refusal: {
        code: "sheet_not_found",
        sheet: input.sheet ?? "",
        candidates: model.sheets.map((s) => s.name),
      },
    };
  const column = input.column;
  if (column === undefined)
    return { ok: true, sheets: sheets.map((sheet) => ({ sheet, cols: null })) };
  const scoped = sheets.map((sheet) => ({ sheet, cols: columnsNamed(model, sheet, column) }));
  if (scoped.some((s) => s.cols.size > 0)) return { ok: true, sheets: scoped };
  const headers = sheets.flatMap((s) =>
    regionsOf(s, model).flatMap((r) => r.columns.flatMap((p) => p.header ?? [])),
  );
  return {
    ok: false,
    refusal: { code: "column_not_found", key: column, headers: [...new Set(headers)].slice(0, 40) },
  };
}

/** Where `needle` lies in `text`, look-alikes folded and case ignored unless matchCase. */
function textMark(text: string, needle: string, matchCase: boolean): Mark | null {
  const map = foldMap(text);
  const hay = matchCase ? map.folded : map.folded.toLowerCase();
  const n = foldMap(needle).folded;
  const at = hay.indexOf(matchCase ? n : n.toLowerCase());
  if (at < 0 || n === "") return null;
  const span = sourceSpanOf(map, text, at, at + n.length);
  return { from: span.from, to: span.to };
}

export interface Match {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  readonly mark: Mark | null;
}

type Matcher = (model: WorkbookModel, c: CellModel, q: FindQuery) => Mark | null | false;

function textMatch(model: WorkbookModel, c: CellModel, q: FindQuery): Mark | null | false {
  const shown = shownText(c, model).shown;
  for (const t of q.text !== undefined ? [q.text] : (q.anyText ?? [])) {
    const m = textMark(shown, t, q.matchCase === true);
    if (m !== null) return m;
  }
  return false;
}

function numberMatch(_model: WorkbookModel, c: CellModel, q: FindQuery): null | false {
  const v = valueOf(c);
  const n = q.number ?? 0;
  return v?.kind === "number" && Math.abs(v.n - n) <= 1e-9 * Math.max(1, Math.abs(v.n))
    ? null
    : false;
}

function formulaMatch(_model: WorkbookModel, c: CellModel, q: FindQuery): null | false {
  const f = c.input.kind === "formula" ? c.input.text : "";
  const want = q.formula ?? "";
  const found =
    q.matchCase === true ? f.includes(want) : f.toLowerCase().includes(want.toLowerCase());
  return f !== "" && found ? null : false;
}

function errorMatch(_model: WorkbookModel, c: CellModel, q: FindQuery): null | false {
  const v = valueOf(c);
  return v?.kind === "error" && (q.error === "any" || q.error?.toUpperCase() === v.e)
    ? null
    : false;
}

/** The cell-by-cell kinds; departures, dependents and precedents are found otherwise. */
const MATCHERS: Partial<Record<FindKind, Matcher>> = {
  text: textMatch,
  anyText: textMatch,
  number: numberMatch,
  formula: formulaMatch,
  error: errorMatch,
};

function departureCells(model: WorkbookModel, s: Scope): Match[] {
  const out: Match[] = [];
  for (const r of regionsOf(s.sheet, model))
    for (const p of r.columns)
      for (const d of p.departures) {
        if (s.cols !== null && !s.cols.has(d.at.col)) continue;
        const cell = s.sheet.cells.get(d.at.row, d.at.col);
        out.push({
          sheet: s.sheet,
          cell: cell ?? emptyCell(s.sheet, d.at.row, d.at.col),
          mark: null,
        });
      }
  return out.sort((a, b) => a.cell.at.row - b.cell.at.row || a.cell.at.col - b.cell.at.col);
}

function emptyCell(sheet: SheetModel, row: number, col: number): CellModel {
  return {
    at: { sheet: sheet.key, row, col },
    input: { kind: "empty" },
    cached: null,
    xf: 0 as XfIndex,
    formula: null,
    cm: null,
    vm: null,
    rich: false,
    role: "own",
    inRow: { start: 0, end: 0 },
  };
}

/** Every matching cell, in tab order, then by row and column. */
export function matchCells(
  model: WorkbookModel,
  scopes: readonly Scope[],
  q: FindQuery,
  kind: FindKind,
): Match[] {
  if (kind === "departures") return scopes.flatMap((s) => departureCells(model, s));
  const match = MATCHERS[kind];
  if (match === undefined) return [];
  const out: Match[] = [];
  for (const s of scopes)
    for (const r of s.sheet.cells.rowNumbers())
      for (const c of s.sheet.cells.row(r)) {
        if (!isFilled(c) || (s.cols !== null && !s.cols.has(c.at.col))) continue;
        const m = match(model, c, q);
        if (m !== false) out.push({ sheet: s.sheet, cell: c, mark: m });
      }
  return out;
}

/** A dependents or precedents address: "Lines!D5:D211", "Lines!140:140", or one on the call's sheet. */
export function addressOf(
  model: WorkbookModel,
  text: string,
  sheetName: string | undefined,
):
  | { ok: true; range: RangeAt; whole: "rows" | "cols" | null }
  | { ok: false; refusal: FindRefusal } {
  const a = parseA1(text);
  if (!a.ok)
    return {
      ok: false,
      refusal: { code: "address_malformed", given: a.given, why: a.why, didYouMean: a.didYouMean },
    };
  const name =
    a.sheet ?? sheetName ?? (model.sheets.length === 1 ? model.sheets[0]?.name : undefined);
  const sheet =
    name === undefined
      ? undefined
      : model.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
  if (sheet === undefined)
    return {
      ok: false,
      refusal: {
        code: "sheet_not_found",
        sheet: name ?? "",
        candidates: model.sheets.map((s) => s.name),
      },
    };
  return { ok: true, range: { sheet: sheet.key, ...a.range }, whole: a.whole };
}

/** What a find cannot search: chart text, notes, and text in drawn shapes. */
export function notSearched(model: WorkbookModel, input: SheetFindInput): string[] {
  const kinds = new Set(model.kept.map((k) => k.kind));
  const out: string[] = [];
  if (kinds.has("chart")) out.push("the charts' titles and labels");
  if (model.sheets.some((s) => s.notes.length > 0)) out.push("notes");
  if (kinds.has("drawing")) out.push("text in shapes");
  return input.query.text === undefined && input.query.anyText === undefined ? [] : out;
}
