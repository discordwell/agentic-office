// chart_data: a chart's series set, added or taken out and its categories given again, as core/charts/figures.ts writes
// a chart's figures. Series given in place each keep their look under another name, as a chart led on by a month does. A
// numberFormat sets the caches', the value axis's and the format of the labels that draw values.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, PartName } from "@agentic-office/types";
import { axisFormatSplice, figuresWritten, kindKept, onFirst, type ChartRead, type NotWritten } from "../charts/index.ts";
import { groundOf } from "./chart-ink.ts";
import { drawable } from "./chart-look.ts";
import { invalid, tableAfter, type DataOp } from "./chart-table.ts";
import { chartClash, chartOf, chartUnit } from "./chart-words.ts";
import { mismatch, pieceExpectOk, pieceLabels } from "./expect.ts";
import { wrongUnit } from "./target.ts";
import { unitAt } from "./units.ts";
import type { DeckWork } from "./work.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

const kept = (anchor: DataOp["anchor"], { why, detail }: NotWritten): RefusalReason => ({
  code: "chart_not_editable",
  anchor,
  why,
  detail,
});

type PieceUnit = NonNullable<ReturnType<typeof chartUnit>>;
interface Target {
  readonly u: PieceUnit;
  readonly part: PartName;
  readonly read: ChartRead;
}

/** The chart the op names, read, of a kind whose data deck.chart writes; else the refusal. */
function targetOf(w: DeckWork, op: DataOp): Target | RefusalReason {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const u = chartUnit(r.value);
  if (u === null) return wrongUnit(r.value, "a chart", null);
  if (!pieceExpectOk(w.bound, u, op.expect))
    return mismatch(w.bound, u.anchor, op.expect, pieceLabels(w.bound, u)[0] ?? "");
  const chart = chartOf(w, u);
  if (chart === null)
    return kept(op.anchor, { why: "kind", detail: "it is a chart type this version does not read" });
  const not = kindKept(w.plan.tokens(chart.part), chart.read);
  return not === null ? { u, ...chart } : kept(op.anchor, not);
}

/** The read with the values of every series on the first axis in `code`, so the caches written again carry it. */
function inFormat(t: XmlTokens, read: ChartRead, code: string | undefined): ChartRead {
  if (code === undefined) return read;
  const first = onFirst(t, read);
  const set = (s: ChartRead["series"][number]) => (first.has(s.el) ? { ...s, values: { ...s.values, formatCode: code } } : s);
  return { ...read, series: read.series.map(set) };
}

export function planChartData(
  w: DeckWork,
  op: DataOp,
  index: number,
  id: OpId,
): RefusalReason | null {
  const t = targetOf(w, op);
  if ("code" in t) return t;
  const { u, part, read } = t;
  const fmt = op.numberFormat;
  if (fmt !== undefined && !drawable(fmt))
    return invalid(
      `ops[${index}].numberFormat`,
      `"${fmt}"`,
      'an Excel code: "#,##0", "$#,##0" or "0.0%"',
    );
  const figures = tableAfter(op, read, index);
  if ("code" in figures) return figures;
  const odd = op.series.find((s) => s.format !== undefined && !drawable(s.format));
  if (odd !== undefined) return invalid(`ops[${index}].series`, `"${odd.format ?? ""}"`, 'an Excel code: "0%" or "0.0%"');
  const tokens = w.plan.tokens(part);
  const out = figuresWritten({
    doc: w.state.doc,
    part,
    tokens,
    read: inFormat(tokens, read, fmt),
    figures,
    colours: op.colours ?? "position",
    labelFormat: fmt,
    ground: groundOf(w, u.slide),
    program: "PowerPoint",
    // A call gives the figures as they are to stand, over a formula too.
    ...(w.ctx.onlyAsked === true ? { over: true as const } : { clear: true as const }),
  });
  if ("why" in out) return kept(op.anchor, out);
  const clash = chartClash(w, part, "data", index, op.anchor);
  if (clash !== null) return clash;
  if (out.book !== null) w.chartBook(out.book.part, op.anchor, out.book.cells, out.book.moves);
  for (const s of out.splices) w.plan.splice(part, s);
  if (out.then !== null) w.plan.reshape(part, out.then);
  const axis = read.axes.find((a) => a.kind === "value");
  if (fmt !== undefined && axis !== undefined)
    w.plan.splice(part, axisFormatSplice(tokens, axis.el, fmt));
  w.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: null });
  return null;
}
