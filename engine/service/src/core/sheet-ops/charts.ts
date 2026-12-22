// Chart ops: each checked against the draft the batch applies to, then all written through one package plan. An edit
// or a delete names a chart by its number on its sheet and its title now, so a miscounted number is refused with the
// sheet's charts (chart-checks.ts). A chart whose plot the core does not model is refused, never rewritten. Each
// added or changed chart's fact says what a reader sees of it (chart-sees.ts); a new one takes the look of the
// workbook's chart nearest it (chart-like.ts).
import type { SheetChartFact, SheetEffect } from "@agentic-office/contracts";
import {
  type Area,
  type ChartOp,
  type OpId,
  type PartName,
  type RangeAt,
} from "@agentic-office/types";
import { PartPlan } from "../deck-write/parts.ts";
import { pagesAcross } from "../printing/index.ts";
import { kindOfPlaces, type NewCategories, type NewSeries } from "../charts/index.ts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { deleteChart, describeChart, moveChart } from "../sheet-write/chart-frames.ts";
import { bookGround } from "../sheet-write/chart-ground.ts";
import {
  addChart,
  editChart,
  writeDrawings,
  type ChartEdit,
  type ChartRoom,
  type ChartSpec,
  type Given,
} from "../sheet-write/charts.ts";
import { relOfType } from "../sml/book-parts.ts";
import {
  readWorkbook,
  type ChartModel,
  type SheetModel,
  type WorkbookModel,
} from "../sml/index.ts";
import { bad, finishProblem, markedOf, named, seriesProblem, type Failed } from "./chart-checks.ts";
import { absolute, categoriesOf, holdsNumbers, rangeOfRef, refOf, seriesOf } from "./chart-points.ts";
import { cellsMeant, wholeCut, type ChartCells } from "./chart-cells.ts";
import { likeChart } from "./chart-like.ts";
import { clearOf } from "./chart-room.ts";
import { seesOf } from "./chart-sees.ts";
import { writableSheet } from "./context.ts";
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

/** A scatter's x values are its categories: cells that hold numbers, or formulas of the same batch. */
function xProblem(
  index: number,
  model: WorkbookModel,
  op: Extract<ChartOp, { op: "add_chart" }>,
): Failed | null {
  if (op.kind !== "scatter") return null;
  const expected = "categories: the cells of the x values, numbers, such as A2:A40";
  if (op.categories === null)
    return bad(index, "categories", "a scatter needs its x values", expected);
  return holdsNumbers(model, op.categories)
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
  const sent = o.op as Extract<ChartOp, { op: "add_chart" }>;
  const { read, ...meant } = cellsMeant(model, sent.series, sent.categories);
  const op = { ...sent, ...meant };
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
    alt: op.alt ?? null,
    ...(op.legend === undefined ? {} : { legend: op.legend }),
    ...(op.tickLabels === undefined ? {} : { tickLabels: op.tickLabels }),
    ...(op.firstAt === undefined ? {} : { firstAt: op.firstAt }),
    stack: op.stack ?? null,
    given: givenIn(op),
    ...(like === null ? {} : { like }),
  };
  const kind = op.places === undefined ? op.kind : kindOfPlaces(op.places);
  const across = pagesAcross(model, sheet, at.left, at.right);
  const part = addChart(plan, sheet, spec, at, room);
  const series = describe(model, spec);
  const fact: SheetChartFact = {
    op: o.id,
    sheet: sheet.name,
    chart: n,
    did: "added",
    kind,
    title: op.title,
    at: absolute(at).replaceAll("$", ""),
    series,
    ...(across.length > 1 ? { across } : {}),
    ...(marked.length > 0 ? { marked: marked.map((k) => texts[k] ?? "") } : {}),
    ...(labels ? { labels: true } : {}),
    ...(read.length > 0 ? { read } : {}),
  };
  const declared: Declared = {
    sheet: sheet.key,
    part,
    deleted: false,
    kind,
    title: op.title,
    series,
  };
  return { fact, declared };
}

const givenIn = (op: Given): Given => ({
  ...(op.places === undefined ? {} : { places: op.places }),
  ...(op.seriesColours === undefined ? {} : { seriesColours: op.seriesColours }),
  ...(op.seriesLabels === undefined ? {} : { seriesLabels: op.seriesLabels }),
  ...(op.dress === undefined ? {} : { dress: op.dress }),
});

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
    ...(op.turn === undefined ? {} : { turn: op.turn }),
    ...(op.stack === undefined ? {} : { stack: op.stack }),
    ...(op.labels === undefined ? {} : { labels: op.labels }),
    ...givenIn(op),
  };
}

/** The cells an edit's ranges mean: the categories it names against the series it keeps, or its series against the ones that stand. */
function editCells(
  model: WorkbookModel,
  chart: ChartModel,
  op: Extract<ChartOp, { op: "edit_chart" }>,
): Partial<Pick<typeof op, "series" | "categories">> & Pick<ChartCells, "read"> {
  const had = rangeOfRef(model, chart.series[0]?.categories ?? null);
  if (op.series !== undefined) return cellsMeant(model, op.series, op.categories === undefined ? had : op.categories);
  if (op.categories == null) return { read: [] };
  const kept = chart.series.flatMap((s) => rangeOfRef(model, s.values) ?? []).map((values) => ({ values }));
  const cut = wholeCut(model, { series: kept, categories: op.categories });
  return cut === null ? { read: [] } : { categories: cut.categories, read: ["whole"] };
}

function editOne(
  plan: PartPlan,
  model: WorkbookModel,
  sheet: SheetModel,
  o: Numbered,
  chart: ChartModel,
  room: ChartRoom,
) {
  const sent = o.op as Extract<ChartOp, { op: "edit_chart" }>;
  const { read, ...meant } = editCells(model, chart, sent);
  const op = { ...sent, ...meant };
  const kind = op.turn ?? chart.kind ?? "column";
  const drawn = op.places === undefined ? kind : kindOfPlaces(op.places);
  const { categories } = op;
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
  const looks = editChart(plan, chart, kind, editOf(op, cats, series), room);
  if (op.alt !== undefined) describeChart(plan, chart, op.alt);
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
    kind: drawn,
    title,
    at: cells(moved ?? chart.at),
    ...(moved === null || was === null ? {} : { from: was }),
    series: now,
    ...(looks === null ? {} : { looks }),
    ...(read.length > 0 ? { read } : {}),
  };
  const declared: Declared = {
    sheet: sheet.key,
    part: chart.part,
    deleted: false,
    kind: drawn,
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
  const room: ChartRoom = { used: [], drawings: new Map(), themed, ground: bookGround(draft.doc) };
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
    const r = editOne(plan, model, sheet, o, chart, room);
    if ("reason" in r) return r;
    facts.push(r.fact);
    declared.push(r.declared);
  }
  writeDrawings(plan, room.drawings);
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
