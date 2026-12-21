// A region as X-A prints it: one ColumnLine per column with its role, class, formula, facts, departures and
// rules, the total line, and the flag each departing cell carries in a row line.
import type { ColumnLine, Departure, RegionView, TotalLine } from "@agentic-office/contracts";
import { columnLetters, formatA1, type CellAt } from "@agentic-office/types";
import type { CellModel, ColumnProfile, Region, SheetModel, WorkbookModel } from "../sml/model.ts";
import { isFilled, textOf } from "./grid.ts";
import { rawText, shownText } from "./shown.ts";

const at1 = (c: CellAt): string =>
  formatA1({ top: c.row, left: c.col, bottom: c.row, right: c.col }, null);

type Typed = Extract<Departure, { kind: "typed_in_formula_column" }>;

function typedRaw(d: Typed): string {
  const v = d.value;
  if (v.kind === "number") return rawText(v.n);
  if (v.kind === "text") return `"${v.s}"`;
  return v.kind === "bool" ? (v.b ? "TRUE" : "FALSE") : v.e;
}

const KIND_WORDS = { number: "number", text: "text", bool: "logical", error: "error" } as const;
/** `model` tells the number format of the cell: a typed date or time is said as the cell shows it. */
function valueText(d: Typed, model?: WorkbookModel): string {
  const c = model?.sheets.find((s) => s.key === d.at.sheet)?.cells.get(d.at.row, d.at.col);
  const kind = c === undefined ? undefined : model?.styles.classOf(c.xf)?.numberFormat.kind;
  if (c !== undefined && model !== undefined && (kind === "date" || kind === "time"))
    return `the typed ${kind} ${shownText(c, model).shown}`;
  return `the typed ${KIND_WORDS[d.value.kind]} ${typedRaw(d)}`;
}

/** "F87 holds the typed number 0.042": a departure as its column line names it. */
export function departureText(d: Departure, model?: WorkbookModel): string {
  const at = at1(d.at);
  switch (d.kind) {
    case "typed_in_formula_column":
      return `${at} holds ${valueText(d, model)}`;
    case "formula_differs":
      return `${at} holds ${d.formula}`;
    case "empty_in_formula_column":
      return `${at} is empty`;
    case "style_differs":
      return `${at} is ${d.style}`;
    case "text_in_number_column":
      return `${at} holds the text "${d.text}"`;
    case "error_value":
      return `${at} shows ${d.error}`;
    case "total_partial":
      return `${at} covers ${formatA1(d.covers, null)}, not ${formatA1(d.dataRows, null)}`;
    case "engine_disagrees":
      return `${at}: Excel saved one value, the engine computes another`;
  }
}

/** "typed 0.042, column F is a formula": the flag after ⚑ in a row line. */
export function departureFlag(d: Departure, p: ColumnProfile): string {
  const col = columnLetters(p.col);
  switch (d.kind) {
    case "typed_in_formula_column":
      return `typed ${typedRaw(d)}, column ${col} is a formula`;
    case "formula_differs":
      return `${d.formula}, column ${col} is ${p.group?.firstFormula ?? "another formula"}`;
    case "empty_in_formula_column":
      return `empty, column ${col} is a formula`;
    case "style_differs":
      return `${d.style}, column ${col} is ${p.style}`;
    case "text_in_number_column":
      return `text, column ${col} holds numbers`;
    case "error_value":
      return "error";
    case "total_partial":
      return `covers ${formatA1(d.covers, null)}, not ${formatA1(d.dataRows, null)}`;
    case "engine_disagrees":
      return "Excel and the engine disagree";
  }
}

export interface ColumnContext {
  readonly model: WorkbookModel;
  readonly sheet: SheetModel;
  readonly region: Region;
  /** The window shows every data row of the region, so counts would only repeat it. */
  readonly allRowsShown: boolean;
}

/** Names whose one range is the column's data rows: "name FundList". */
function namesOf(ctx: ColumnContext, col: number): string[] {
  const d = ctx.region.data;
  return ctx.model.names.flatMap((n) => {
    const ref = n.refs[0];
    if (n.refs.length !== 1 || n.builtin !== null || n.hidden || ref === undefined) return [];
    if ((ref.kind !== "range" && ref.kind !== "cell") || ref.sheet !== ctx.sheet.key) return [];
    const r = ref.range;
    return r.left === col && r.right === col && r.top === d.first && r.bottom === d.last
      ? [`name ${n.name}`]
      : [];
  });
}

function validationText(p: ColumnProfile): string[] {
  const v = p.validation;
  if (v === null || v.type === "any") return [];
  if (v.type === "list")
    return [v.listValues === null ? `list from ${v.formula1}` : `list: ${v.listValues.join(", ")}`];
  const between = v.formula2 === null ? v.formula1 : `${v.formula1} to ${v.formula2}`;
  return [`validation: ${v.type} ${v.operator ?? "between"} ${between}`];
}

function distinct(ctx: ColumnContext, col: number): number {
  const seen = new Set<string>();
  for (let r = ctx.region.data.first; r <= ctx.region.data.last; r++) {
    const t = textOf(ctx.sheet.cells.get(r, col));
    if (t !== null) seen.add(t);
  }
  return seen.size;
}

function countFacts(ctx: ColumnContext, p: ColumnProfile): string[] {
  if (ctx.allRowsShown) return [];
  if (p.role === "input") return [`${p.filled} filled`];
  if (p.role !== "label") return [];
  if (ctx.region.keyColumn !== p.col && p.values !== null)
    return [p.values.top.map((v) => `${v.text} ${v.rows}`).join(", ")];
  return [`${distinct(ctx, p.col)} distinct`];
}

function blankFacts(p: ColumnProfile): string[] {
  if (p.role === "formula" || p.blanks.rows.length === 0) return [];
  const col = columnLetters(p.col);
  const listed = p.blanks.rows.map((r) => `${col}${r}`).join(", ");
  return [`empty: ${listed}${p.blanks.more > 0 ? ` and ${p.blanks.more} more` : ""}`];
}

function facts(ctx: ColumnContext, p: ColumnProfile): string[] {
  const out = [
    ...validationText(p),
    ...namesOf(ctx, p.col),
    ...countFacts(ctx, p),
    ...blankFacts(p),
  ];
  if (p.codes) out.push("codes, kept as text");
  if (p.type === "mixed") out.push("mixed types");
  if (ctx.sheet.cols.get(p.col)?.hidden === true) out.push("hidden");
  return out;
}

function rulesOn(ctx: ColumnContext, col: number): string[] {
  const d = ctx.region.data;
  return ctx.sheet.conditional.flatMap((cf) => {
    const first = cf.at.find(
      (a) => a.right >= ctx.region.range.left && a.left <= ctx.region.range.right,
    );
    const mine = first !== undefined && Math.max(first.left, ctx.region.range.left) === col;
    const rows = cf.at.some((a) => a.top <= d.last && a.bottom >= d.first);
    return mine && rows
      ? [`${cf.summary}, on ${cf.at.map((a) => formatA1(a, null)).join(" ")}`]
      : [];
  });
}

/** A formula column with no shared pattern whose cells a spill fills: its anchor, as "spilled from A2". */
function spillFrom(ctx: ColumnContext, p: ColumnProfile): CellModel | null {
  if (p.role !== "formula" || p.group !== null) return null;
  for (let r = ctx.region.data.first; r <= ctx.region.data.last; r++) {
    const c = ctx.sheet.cells.get(r, p.col);
    if (c?.role === "spill_anchor" || c?.role === "array_master") return c;
  }
  return null;
}

export function columnLine(ctx: ColumnContext, p: ColumnProfile): ColumnLine {
  const col = columnLetters(p.col);
  const g = p.group;
  const spill = spillFrom(ctx, p);
  const anchor = spill === null ? null : `${col}${spill.at.row}`;
  const row = ctx.region.headerRow;
  const head = row === null || p.header === null ? undefined : ctx.sheet.cells.get(row, p.col);
  return {
    col,
    header: p.header,
    headerStyle: head === undefined ? null : (ctx.model.styles.classOf(head.xf)?.id ?? null),
    role: p.role,
    key: ctx.region.keyColumn === p.col,
    type: p.type,
    style: p.style,
    formula: g?.firstFormula ?? (spill?.input.kind === "formula" ? spill.input.text : null),
    fills: g === null ? null : `${col}${g.first.row}, same to ${col}${g.last.row}`,
    facts: [...(anchor === null ? [] : [`spilled from ${anchor}`]), ...facts(ctx, p)],
    departures: p.departures.map((d) => departureText(d, ctx.model)),
    rules: rulesOn(ctx, p.col),
  };
}

export function totalLine(ctx: ColumnContext): TotalLine | null {
  const row = ctx.region.totalRow;
  if (row === null) return null;
  const r = ctx.region.range;
  const cells = ctx.sheet.cells
    .row(row)
    .filter((c) => isFilled(c) && c.at.col >= r.left && c.at.col <= r.right);
  const label = cells[0];
  return {
    row,
    style: label === undefined ? null : (ctx.model.styles.classOf(label.xf)?.id ?? null),
    cells: cells.map((c) => ({
      col: columnLetters(c.at.col),
      text: c.input.kind === "formula" ? null : textOf(c),
      formula: c.input.kind === "formula" ? c.input.text : null,
      shown: shownText(c, ctx.model).shown,
    })),
  };
}

export function regionView(ctx: ColumnContext): RegionView {
  const r = ctx.region;
  const table = r.source === "excel_table" ? (r.id as string) : null;
  return {
    range: formatA1(r.range, null),
    source: r.source,
    table,
    header: r.headerRow,
    data: r.data,
    total: r.totalRow,
    columns: r.columns.map((p) => columnLine(ctx, p)),
    totals: totalLine(ctx),
  };
}
