// Chart ops: each checked against the draft the batch applies to, then all written through one package plan. An edit
// or a delete names a chart by its number on its sheet and its title now, so a miscounted number is refused with the
// sheet's charts (chart-checks.ts). A chart whose plot the core does not model is refused, never rewritten. Each
// added or changed chart's fact says what a reader sees of it (chart-sees.ts); a new one takes the look of the
// workbook's chart nearest it (chart-like.ts).
import type { SheetChartFact, SheetEffect } from "@agentic-office/contracts";
import {
  columnLetters,
  parseA1,
  quoteSheet,
  type Area,
  type ChartKind,
  type ChartOp,
  type ChartSeriesIn,
  type OpId,
  type PartName,
  type RangeAt,
} from "@agentic-office/types";
import { PartPlan } from "../deck-write/parts.ts";
import { pagesAcross } from "../printing/index.ts";
import { valueOf } from "../regions/grid.ts";
import { shownText } from "../regions/shown.ts";
import type { NewCategories, NewPoints, NewSeries } from "../charts/index.ts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { deleteChart, moveChart } from "../sheet-write/chart-frames.ts";
import {
  addChart,
  editChart,
  writeDrawings,
  type ChartEdit,
  type ChartRoom,
  type ChartSpec,
} from "../sheet-write/charts.ts";
import { relOfType } from "../sml/book-parts.ts";
import {
  readWorkbook,
  type CellModel,
  type ChartModel,
  type SheetModel,
  type WorkbookModel,
} from "../sml/index.ts";
import { bad, finishProblem, markedOf, named, seriesProblem, type Failed } from "./chart-checks.ts";
import { likeChart } from "./chart-like.ts";
import { clearOf } from "./chart-room.ts";
import { seesOf } from "./chart-sees.ts";
import { sheetOf, writableSheet } from "./context.ts";
import type { SheetDraft } from "./types.ts";

type Declared = NonNullable<SheetEffect["charts"]>[number];
export interface ChartsDone {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly facts: readonly SheetChartFact[];
  readonly declared: readonly Declared[];
}
interface Numbered {
  readonly op: ChartOp;
  readonly id: OpId;
  readonly index: number;
}

const absolute = (a: Area): string => {
  const c = (row: number, col: number) => `$${columnLetters(col)}$${row}`;
  const first = c(a.top, a.left);
  return a.top === a.bottom && a.left === a.right ? first : `${first}:${c(a.bottom, a.right)}`;
};

function refOf(model: WorkbookModel, r: RangeAt): string {
  return `${quoteSheet(sheetOf(model, r.sheet)?.name ?? "")}!${absolute(r)}`;
}

function cellsOf(model: WorkbookModel, r: RangeAt): (CellModel | undefined)[] {
  const sheet = sheetOf(model, r.sheet);
  const out: (CellModel | undefined)[] = [];
  for (let row = r.top; row <= r.bottom; row++)
    for (let col = r.left; col <= r.right; col++) out.push(sheet?.cells.get(row, col));
  return out;
}

const textsOf = (model: WorkbookModel, r: RangeAt): NewPoints<string> => ({
  ref: refOf(model, r),
  points: cellsOf(model, r).map((c) => (c === undefined ? "" : shownText(c, model).shown)),
});
/** The cells' values, with the number format of the first that holds a number, which a linked axis shows. */
function numbersOf(model: WorkbookModel, r: RangeAt): NewPoints<number | null> {
  const cells = cellsOf(model, r);
  const points = cells.map((c) => {
    const v = c === undefined ? null : valueOf(c);
    return v?.kind === "number" ? v.n : null;
  });
  const first = cells[points.findIndex((p) => p !== null)];
  const code = first === undefined ? undefined : model.styles.classOf(first.xf)?.numberFormat.code;
  return { ref: refOf(model, r), points, ...(code === undefined ? {} : { formatCode: code }) };
}

/** What the series are drawn against: the cells' texts, or a scatter's x values as numbers. */
const categoriesOf = (model: WorkbookModel, kind: ChartKind, r: RangeAt): NewCategories =>
  kind === "scatter" ? numbersOf(model, r) : textsOf(model, r);

function seriesOf(model: WorkbookModel, s: ChartSeriesIn): NewSeries {
  if (s.name === undefined) return { name: null, values: numbersOf(model, s.values) };
  if ("text" in s.name)
    return { name: { ref: null, text: s.name.text }, values: numbersOf(model, s.values) };
  const { sheet, row, col } = s.name;
  const cell = textsOf(model, { sheet, top: row, left: col, bottom: row, right: col });
  return {
    name: { ref: cell.ref, text: cell.points[0] ?? "" },
    values: numbersOf(model, s.values),
  };
}

/** A chart's stored reference as a range of the model, as a new series' categories take it. */
function rangeOfRef(model: WorkbookModel, ref: string | null): RangeAt | null {
  const p = ref === null ? null : parseA1(ref);
  if (p === null || !p.ok || p.sheet === null) return null;
  const name = p.sheet.toLowerCase();
  const sheet = model.sheets.find((s) => s.name.toLowerCase() === name);
  return sheet === undefined ? null : { sheet: sheet.key, ...p.range };
}

/**
 * Where a chart with no `at` goes, 8 columns by 15 rows: two columns right of the sheet's content, or below it when
 * beside it would print across a page edge and below would not; each moved down past the charts and filled cells it
 * would cover, so it sits clear.
 */
function placed(model: WorkbookModel, sheet: SheetModel, at: RangeAt | null): Area {
  if (at !== null && (at.top !== at.bottom || at.left !== at.right)) return at;
  const box = (top: number, left: number): Area => ({
    top,
    left,
    bottom: top + 14,
    right: left + 7,
  });
  if (at !== null) return box(at.top, at.left);
  const beside = clearOf(sheet, box(sheet.used?.top ?? 1, (sheet.used?.right ?? 0) + 2));
  const below = clearOf(sheet, box((sheet.used?.bottom ?? 0) + 2, sheet.used?.left ?? 1));
  const one = (a: Area): boolean => pagesAcross(model, sheet, a.left, a.right).length === 1;
  return one(beside) || !one(below) ? beside : below;
}

/** Where an edit's `at` puts a chart: over its cells, or from its one cell at the size the chart has now. */
function movedTo(model: WorkbookModel, sheet: SheetModel, chart: ChartModel, at: RangeAt): Area {
  const was = chart.at;
  if (was === null || at.top !== at.bottom || at.left !== at.right) return placed(model, sheet, at);
  return {
    top: at.top,
    left: at.left,
    bottom: at.top + was.bottom - was.top,
    right: at.left + was.right - was.left,
  };
}

const describe = (
  model: WorkbookModel,
  spec: Pick<ChartSpec, "series" | "categories">,
): SheetChartFact["series"] =>
  spec.series.map((s) => ({
    name: s.name === null ? null : (s.name.ref ?? `"${s.name.text}"`),
    categories: spec.categories?.ref ?? null,
    values: s.values.ref,
  }));

/** A scatter's x values are its categories: cells that hold numbers. */
function xProblem(
  index: number,
  model: WorkbookModel,
  op: Extract<ChartOp, { op: "add_chart" }>,
): Failed | null {
  if (op.kind !== "scatter") return null;
  const expected = "categories: the cells of the x values, numbers, such as A2:A40";
  if (op.categories === null)
    return bad(index, "categories", "a scatter needs its x values", expected);
  return numbersOf(model, op.categories).points.some((v) => v !== null)
    ? null
    : bad(index, "categories", `${refOf(model, op.categories)} holds no numbers`, expected);
}

function addOne(
  plan: PartPlan,
  model: WorkbookModel,
  sheet: SheetModel,
  o: Numbered,
  room: ChartRoom,
  n: number,
) {
  const op = o.op as Extract<ChartOp, { op: "add_chart" }>;
  const problem =
    seriesProblem(o.index, op.series, op.categories) ??
    finishProblem(o.index, op.kind, op) ??
    xProblem(o.index, model, op);
  if (problem !== null) return problem;
  const categories = op.categories === null ? null : categoriesOf(model, op.kind, op.categories);
  const points: readonly (string | number | null)[] = categories?.points ?? [];
  const texts = points.map((p) => (typeof p === "string" ? p : ""));
  const marked = markedOf(o.index, op, texts);
  if (!Array.isArray(marked)) return marked;
  const at = placed(model, sheet, op.at);
  const like = likeChart(plan, model, sheet, at);
  const labels = op.labels ?? like?.labels === true;
  const spec: ChartSpec = {
    kind: op.kind,
    title: op.title,
    categories,
    series: op.series.map((s) => seriesOf(model, s)),
    axes: { categories: op.axes?.categories ?? null, values: op.axes?.values ?? null },
    numberFormat: op.numberFormat ?? null,
    marked,
    labels,
    ...(op.legend === undefined ? {} : { legend: op.legend }),
    ...(op.tickLabels === undefined ? {} : { tickLabels: op.tickLabels }),
    ...(op.firstAt === undefined ? {} : { firstAt: op.firstAt }),
    stack: op.stack ?? null,
    ...(like === null ? {} : { like }),
  };
  const across = pagesAcross(model, sheet, at.left, at.right);
  const part = addChart(plan, sheet, spec, at, room);
  const series = describe(model, spec);
  const fact: SheetChartFact = {
    op: o.id,
    sheet: sheet.name,
    chart: n,
    did: "added",
    kind: op.kind,
    title: op.title,
    at: absolute(at).replaceAll("$", ""),
    series,
    ...(across.length > 1 ? { across } : {}),
    ...(marked.length > 0 ? { marked: marked.map((k) => texts[k] ?? "") } : {}),
    ...(labels ? { labels: true } : {}),
  };
  const declared: Declared = {
    sheet: sheet.key,
    part,
    deleted: false,
    kind: op.kind,
    title: op.title,
    series,
  };
  return { fact, declared };
}

/** What an edit sets, each field only when the op sends it. */
function editOf(
  op: Extract<ChartOp, { op: "edit_chart" }>,
  cats: NewCategories | null | undefined,
  series: readonly NewSeries[] | undefined,
): ChartEdit {
  return {
    ...(op.title === undefined ? {} : { title: op.title }),
    ...(cats === undefined ? {} : { categories: cats }),
    ...(series === undefined ? {} : { series }),
    ...(op.axes === undefined ? {} : { axes: op.axes }),
    ...(op.numberFormat === undefined ? {} : { numberFormat: op.numberFormat }),
    ...(op.legend === undefined ? {} : { legend: op.legend }),
    ...(op.tickLabels === undefined ? {} : { tickLabels: op.tickLabels }),
    ...(op.firstAt === undefined ? {} : { firstAt: op.firstAt }),
    ...(op.stack === undefined ? {} : { stack: op.stack }),
  };
}

function editOne(
  plan: PartPlan,
  model: WorkbookModel,
  sheet: SheetModel,
  o: Numbered,
  chart: ChartModel,
  themed: boolean,
) {
  const op = o.op as Extract<ChartOp, { op: "edit_chart" }>;
  const kind = chart.kind ?? "column";
  const categories =
    op.categories !== undefined
      ? op.categories
      : op.series === undefined
        ? undefined
        : rangeOfRef(model, chart.series[0]?.categories ?? null);
  if (op.series !== undefined) {
    const problem = seriesProblem(o.index, op.series, categories ?? null);
    if (problem !== null) return problem;
  }
  const finish = finishProblem(o.index, kind, op);
  if (finish !== null) return finish;
  const cats =
    categories === undefined
      ? undefined
      : categories === null
        ? null
        : categoriesOf(model, kind, categories);
  const series = op.series?.map((s) => seriesOf(model, s));
  const moved = op.at === undefined ? null : movedTo(model, sheet, chart, op.at);
  if (moved !== null && !moveChart(plan, chart, moved))
    return bad(
      o.index,
      "at",
      `chart ${chart.n} is anchored to one cell or to the page, which a save does not move`,
      "its line deleted and added again with the `at`",
    );
  editChart(plan, chart, kind, editOf(op, cats, series), themed);
  const title = op.title === undefined ? chart.title : op.title;
  const now: SheetChartFact["series"] =
    series === undefined
      ? chart.series.map((s) => (cats === undefined ? s : { ...s, categories: cats?.ref ?? null }))
      : describe(model, { categories: cats ?? null, series });
  const cells = (a: Area | null): string | null =>
    a === null ? null : absolute(a).replaceAll("$", "");
  const was = cells(chart.at);
  const fact: SheetChartFact = {
    op: o.id,
    sheet: sheet.name,
    chart: chart.n,
    did: "changed",
    kind,
    title,
    at: cells(moved ?? chart.at),
    ...(moved === null || was === null ? {} : { from: was }),
    series: now,
  };
  const declared: Declared = {
    sheet: sheet.key,
    part: chart.part,
    deleted: false,
    kind,
    title,
    series: now,
  };
  return { fact, declared };
}

/** Every chart op of the batch on `draft`, in the order sent, then the package written and read again. */
export function applyCharts(draft: SheetDraft, ops: readonly Numbered[]): ChartsDone | Failed {
  const plan = new PartPlan(draft.doc);
  const model = draft.model;
  const themed =
    relOfType(relationshipsOf(draft.doc, mainDocumentPart(draft.doc)), "theme") !== undefined;
  const room: ChartRoom = { used: [], fresh: new Map(), themed };
  const facts: SheetChartFact[] = [];
  const declared: Declared[] = [];
  const seen = new Set<string>();
  for (const o of ops) {
    const sheet = writableSheet(model, o.op.sheet);
    if ("code" in sheet) return { reason: sheet, index: o.index };
    if (o.op.op === "add_chart") {
      const added = facts.filter((f) => f.sheet === sheet.name && f.did === "added").length;
      const r = addOne(plan, model, sheet, o, room, sheet.charts.length + added + 1);
      if ("reason" in r) return r;
      facts.push(r.fact);
      declared.push(r.declared);
      continue;
    }
    const chart = named(sheet, o.op, o.index);
    if ("reason" in chart) return chart;
    if (seen.has(chart.part))
      return bad(
        o.index,
        "chart",
        `chart ${chart.n} is named twice in one call`,
        "each chart once in a call",
      );
    seen.add(chart.part);
    if (o.op.op === "delete_chart") {
      deleteChart(plan, chart);
      facts.push({
        op: o.id,
        sheet: sheet.name,
        chart: chart.n,
        did: "deleted",
        kind: chart.kind,
        title: chart.title,
        at: null,
        series: chart.series,
      });
      declared.push({
        sheet: sheet.key,
        part: chart.part,
        deleted: true,
        kind: chart.kind,
        title: chart.title,
        series: chart.series,
      });
      continue;
    }
    const r = editOne(plan, model, sheet, o, chart, themed);
    if ("reason" in r) return r;
    facts.push(r.fact);
    declared.push(r.declared);
  }
  writeDrawings(plan, room.fresh);
  const built = plan.build();
  if (!built.ok)
    return {
      reason: {
        code: "core_fault",
        guard: "post_write_check",
        id: `chart_write: ${built.refusal.detail}`,
      },
      index: ops[0]?.index ?? 0,
    };
  const read = readWorkbook(built.doc);
  if (!read.ok)
    return {
      reason: {
        code: "core_fault",
        guard: "post_write_check",
        id: `reread: ${read.refusal.detail}`,
      },
      index: ops[0]?.index ?? 0,
    };
  const shown = facts.map((f, i) => {
    const part = declared[i]?.part;
    const sees = f.did === "deleted" || part === undefined ? null : seesOf(built.doc, part);
    return sees === null ? f : { ...f, sees };
  });
  return {
    book: { doc: built.doc, model: read.model },
    parts: built.parts,
    facts: shown,
    declared,
  };
}
