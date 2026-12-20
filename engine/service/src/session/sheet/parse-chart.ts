// sheet.chart as ops: each item one of add, edit and delete; its ranges parsed in draft `base` on the call's sheet
// unless they name another; a series' name a cell, or its typed text.
import type {
  ChartItem,
  RefusalReason,
  SheetChartInput,
  SheetReceiptNote,
} from "@agentic-office/contracts";
import type {
  ChartKind,
  ChartOp,
  ChartSeriesIn,
  DraftRev,
  RangeAt,
  SheetKey,
} from "@agentic-office/types";
import { addressOf, callSheet, sheetFor, type CallSheet } from "./names.ts";
import type { OpsParsed } from "./parse.ts";
import type { SentOp, SheetView } from "./types.ts";

const bad = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});
const isReason = (x: unknown): x is RefusalReason =>
  typeof x === "object" && x !== null && "code" in x;
/** The axis titles and the value axis's format, as sent. */
const finishOf = (item: ChartItem) => ({
  ...(item.axes === undefined ? {} : { axes: item.axes }),
  ...(item.numberFormat === undefined ? {} : { numberFormat: item.numberFormat }),
});
/** A new chart's marked categories and value labels, as sent. */
const answerOf = (item: ChartItem) => ({
  ...(item.mark === undefined ? {} : { mark: item.mark }),
  ...(item.labels === undefined ? {} : { labels: item.labels }),
});

interface Ctx {
  readonly view: SheetView;
  readonly call: CallSheet;
  readonly notes: SheetReceiptNote[];
}

function rangeOf(c: Ctx, text: string, field: string): RangeAt | RefusalReason {
  const a = addressOf(c.view, text, c.call, field, c.notes);
  return isReason(a) ? a : a.range;
}

function seriesOf(c: Ctx, item: ChartItem, i: number): ChartSeriesIn[] | RefusalReason {
  const out: ChartSeriesIn[] = [];
  for (const [k, s] of (item.series ?? []).entries()) {
    const values = rangeOf(c, s.values, `charts[${i}].series[${k}].values`);
    if (isReason(values)) return values;
    if (s.name === undefined || typeof s.name !== "string") {
      out.push({ values, ...(s.name === undefined ? {} : { name: s.name }) });
      continue;
    }
    const name = rangeOf(c, s.name, `charts[${i}].series[${k}].name`);
    if (isReason(name)) return name;
    out.push({ values, name: { sheet: name.sheet, row: name.top, col: name.left } });
  }
  return out;
}

interface Parts {
  readonly sheet: SheetKey;
  readonly series: ChartSeriesIn[];
  /** undefined: not sent; null: none. */
  readonly categories: RangeAt | null | undefined;
}

function addOp(
  c: Ctx,
  item: ChartItem,
  i: number,
  p: Parts,
  kind: ChartKind,
): ChartOp | RefusalReason {
  if (p.series.length === 0)
    return bad(`charts[${i}].series`, "a new chart needs its series", "series with values");
  const at = item.at === undefined ? null : rangeOf(c, item.at, `charts[${i}].at`);
  if (at !== null && isReason(at)) return at;
  const { sheet, series } = p;
  return {
    op: "add_chart",
    sheet,
    kind,
    title: item.title ?? null,
    categories: p.categories ?? null,
    series,
    at,
    ...finishOf(item),
    ...answerOf(item),
  };
}

function changeOp(c: Ctx, item: ChartItem, i: number, p: Parts): ChartOp | RefusalReason {
  const chart = item.edit ?? item.delete ?? 0;
  if (item.expect === undefined)
    return bad(
      `charts[${i}].expect`,
      "an edit or a delete names the chart's title",
      'its title as a read shows it, or "untitled"',
    );
  const { sheet, categories, series } = p;
  if (item.delete !== undefined) return { op: "delete_chart", sheet, chart, expect: item.expect };
  if (item.mark !== undefined || item.labels !== undefined)
    return bad(
      `charts[${i}].${item.mark === undefined ? "labels" : "mark"}`,
      "mark and labels are set when a chart is added",
      "the chart deleted and added again with them",
    );
  const at = item.at === undefined ? undefined : rangeOf(c, item.at, `charts[${i}].at`);
  if (at !== undefined && isReason(at)) return at;
  return {
    op: "edit_chart",
    sheet,
    chart,
    expect: item.expect,
    ...(at === undefined ? {} : { at }),
    ...(item.title === undefined ? {} : { title: item.title }),
    ...(categories === undefined ? {} : { categories }),
    ...(item.series === undefined ? {} : { series }),
    ...finishOf(item),
  };
}

function chartOp(c: Ctx, item: ChartItem, i: number): ChartOp | RefusalReason {
  const verbs = [item.add, item.edit, item.delete].filter((v) => v !== undefined);
  if (verbs.length !== 1)
    return bad(
      `charts[${i}]`,
      "a chart item takes exactly one of add, edit and delete",
      "add, edit or delete",
    );
  const sheet = sheetFor(c.view, null, c.call, c.notes);
  if (isReason(sheet)) return sheet;
  const series = seriesOf(c, item, i);
  if (isReason(series)) return series;
  const categories =
    item.categories === undefined || item.categories === null
      ? item.categories
      : rangeOf(c, item.categories, `charts[${i}].categories`);
  if (categories !== undefined && isReason(categories)) return categories;
  const p: Parts = { sheet, series, categories };
  return item.add === undefined ? changeOp(c, item, i, p) : addOp(c, item, i, p, item.add);
}

export function chartsOp(view: SheetView, input: SheetChartInput): OpsParsed {
  const base = input.base as DraftRev;
  const call = callSheet(view, input.sheet, base);
  if (isReason(call)) return { ok: false, reason: call };
  const c: Ctx = { view, call, notes: [] };
  const ops: ChartOp[] = [];
  const sent: SentOp[] = [];
  for (const [i, item] of input.charts.entries()) {
    const op = chartOp(c, item, i);
    if (isReason(op)) return { ok: false, reason: op };
    ops.push(op);
    const verb =
      item.add !== undefined
        ? `add ${item.add}`
        : item.edit !== undefined
          ? `edit chart ${item.edit}`
          : `delete chart ${item.delete}`;
    sent.push({
      sent: `${verb} on ${input.sheet} in draft ${base}`,
      guard: item.expect === undefined ? "base_only" : "expect",
    });
  }
  return { ok: true, ops, sent, notes: c.notes };
}
