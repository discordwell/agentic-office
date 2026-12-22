// chart_look: a chart's text sizes, its series' colours, its value axis's ends, its stacking, its legend's place
// and where its categories' names stand,
// written in the chart's own part as PowerPoint writes them: a size on each element of its part (core/charts/text-sizes.ts), a series'
// colour as its own fill, a line's in its a:ln, a theme colour as a scheme colour so it follows the theme, an end as
// c:min or c:max in the axis's c:scaling, a stack as its plot's c:grouping (core/charts/stack.ts). A part the chart does
// not draw or a series it does not hold is refused with what it has, and so is a series' colour where a plot draws one
// per point, and a stack where its plot's series do not stack.
import type { RefusalReason } from "@agentic-office/contracts";
import type { ChartSeriesPlace, ChartTextPart, DeckChartOp, OpId } from "@agentic-office/types";
import {
  A,
  boundPrefix,
  categoryAxis,
  CHART,
  chartTextSizes,
  keptColour,
  legendSplices,
  perPoint,
  placesOf,
  placeSeries,
  stackSplices,
  textSizeSplices,
  tickLabelsAt,
  tickLabelSplice,
  type ChartRead,
} from "../charts/index.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { kid } from "../sml/xml.ts";
import { elementRange, tagName } from "../xml/access.ts";
import { chartClash, chartOf, chartUnit } from "./chart-words.ts";
import { mismatch, pieceExpectOk, pieceLabels } from "./expect.ts";
import { wrongUnit } from "./target.ts";
import { unitAt } from "./units.ts";
import type { DeckWork } from "./work.ts";

type LookOp = Extract<DeckChartOp, { op: "chart_look" }>;

const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/**
 * Each part's size the op asks for, the last for a part named twice, `all` every part's the op does not name; one equal
 * to its size now writes nothing.
 */
function sizeSplices(
  t: XmlTokens,
  read: ChartRead,
  op: LookOp,
  index: number,
): XmlSplice[] | RefusalReason {
  // A legend the op takes out has no size to set, and a new one is made at its size (legendOf).
  const adds = read.legend === null && op.legend != null;
  const have = chartTextSizes(t, read).filter((h) => h.part !== "legend" || op.legend !== null);
  const asked = new Map<ChartTextPart, { pt: number; j: number }>();
  op.sizes.forEach((s, j) => {
    if (s.part === "all") for (const h of have) asked.set(h.part, { pt: s.pt, j });
  });
  op.sizes.forEach((s, j) => {
    if (s.part !== "all") asked.set(s.part, { pt: s.pt, j });
  });
  const out: XmlSplice[] = [];
  for (const [part, { pt, j }] of asked) {
    if (part === "legend" && adds) continue;
    const at = have.find((h) => h.part === part);
    if (at === undefined)
      return invalid(
        `ops[${index}].sizes[${j}].part`,
        `the chart draws no ${part}`,
        `one of: ${have.map((h) => h.part).join(", ")}`,
      );
    const sz = Math.round(pt * 100);
    if (sz !== at.sz) out.push(...textSizeSplices(t, at, sz));
  }
  return out;
}

/** Each named series' colour as its own fill, the last for a series named twice. */
function colourSplices(
  t: XmlTokens,
  read: ChartRead,
  op: LookOp,
  index: number,
): XmlSplice[] | RefusalReason {
  const a = boundPrefix(t, A);
  const root = tagName(t, t.root);
  const x = {
    p: root.includes(":") ? `${root.split(":")[0] ?? ""}:` : "",
    a: a ?? "a:",
    bound: a !== null,
  };
  const names = read.series.map((s) => s.name?.text ?? "");
  const asked = new Map<string, { colour: string; j: number }>();
  op.colours.forEach((c, j) => asked.set(c.series, { colour: c.colour, j }));
  const out: XmlSplice[] = [];
  for (const [name, { colour, j }] of asked) {
    const s = read.series[names.indexOf(name)];
    const path = `ops[${index}].seriesColours[${j}].series`;
    if (s === undefined)
      return invalid(path, `no series "${name}"`, `one of: "${names.join('", "')}"`);
    const plot = read.plots[s.plot];
    const inPlot = read.series.filter((r) => r.plot === s.plot).length;
    if (plot === undefined || perPoint(t, plot.el, inPlot))
      return invalid(
        path,
        `"${name}" is drawn in a colour a point`,
        "a series of a chart that draws each series in one colour",
      );
    const xml = /^[0-9A-F]{6}$/u.test(colour)
      ? `<${x.a}srgbClr val="${colour}"/>`
      : `<${x.a}schemeClr val="${colour}"/>`;
    out.push(...keptColour(t, s.el, xml, x));
  }
  return out;
}

/** Where each series is drawn once those the op names are where it says; null where it moves none. */
function placesAfter(t: XmlTokens, read: ChartRead, op: LookOp, index: number): readonly ChartSeriesPlace[] | RefusalReason | null {
  const asked = op.places ?? [];
  if (asked.length === 0) return null;
  const now = placesOf(t, read);
  const names = read.series.map((s) => s.name?.text ?? "");
  const path = `ops[${index}].seriesPlaces`;
  const what = read.plots.map((x) => x.words).join(" and ") || "chart";
  if (now === null) return invalid(path, `a ${what} draws no series as another kind`, "a chart of columns, lines or areas");
  const unknown = asked.find((x) => !names.includes(x.series));
  if (unknown !== undefined) return invalid(path, `no series "${unknown.series}"`, `one of: "${names.join('", "')}"`);
  const want = now.map((x, i) => {
    const a = asked.findLast((y) => y.series === names[i]);
    return a === undefined ? x : { as: a.as, second: a.second };
  });
  if (want.every((x) => x.second)) return invalid(path, "every series on the second axis", "one series at least on the first");
  return want.every((x, i) => x.as === now[i]?.as && x.second === now[i].second) ? null : want;
}

/**
 * The value axis's c:scaling with the ends the op asks for, its other children kept, in the schema's order (logBase,
 * orientation, max, min); none where it has those ends now.
 */
function axisSplices(
  t: XmlTokens,
  read: ChartRead,
  op: LookOp,
  index: number,
): XmlSplice[] | RefusalReason {
  if (op.axis === undefined) return [];
  const axis = read.axes.find((a) => a.kind === "value");
  if (axis === undefined)
    return invalid(`ops[${index}].valueAxis`, "the chart draws no value axis", "a chart with one");
  if (axis.min === op.axis.min && axis.max === op.axis.max) return [];
  const scaling = kid(t, axis.el, "scaling", CHART);
  const c = tagName(t, axis.el).replace(/[^:]*$/u, "");
  const kept = (name: string): string => {
    const k = scaling === undefined ? undefined : kid(t, scaling, name, CHART);
    if (k === undefined) return "";
    const r = elementRange(t, k);
    return t.source.slice(r.from, r.to);
  };
  const end = (name: string, v: number | null): string =>
    v === null ? "" : `<${c}${name} val="${v}"/>`;
  const orientation = kept("orientation") || `<${c}orientation val="minMax"/>`;
  const xml = `<${c}scaling>${kept("logBase")}${orientation}${end("max", op.axis.max)}${end("min", op.axis.min)}${kept("extLst")}</${c}scaling>`;
  if (scaling !== undefined) return [{ ...elementRange(t, scaling), text: xml }];
  const id = kid(t, axis.el, "axId", CHART);
  const at = id === undefined ? (t.start[axis.el + 1] ?? 0) : elementRange(t, id).to;
  return [{ from: at, to: at, text: xml }];
}

/** Plots whose series stack; a line's only come apart again. */
const STACKS = new Set(["barChart", "bar3DChart", "areaChart", "area3DChart"]);
const UNSTACKS = new Set([...STACKS, "lineChart", "line3DChart"]);

/** The chart's plot of bars or areas stacked as the op asks; none where it stacks so now. */
function stackOf(
  t: XmlTokens,
  read: ChartRead,
  op: LookOp,
  index: number,
): XmlSplice[] | RefusalReason {
  if (op.stack === undefined) return [];
  const can = op.stack === null ? UNSTACKS : STACKS;
  const plot = read.plots.length > 1 && placesOf(t, read) === null ? undefined : read.plots.find((x) => can.has(x.local));
  if (plot === undefined)
    return invalid(
      `ops[${index}].stack`,
      `a ${read.plots.map((x) => x.words).join(" and ") || "chart"} does not stack its series`,
      "a bar, column or area chart",
    );
  return plot.stack === op.stack ? [] : stackSplices(t, plot.el, op.stack);
}

/** The legend at the side the op names, or none; nothing where it is so now. */
function legendOf(t: XmlTokens, read: ChartRead, op: LookOp): XmlSplice[] {
  if (op.legend === undefined) return [];
  if (op.legend === read.legend) return [];
  const sizeOf = (part: string): number | undefined => op.sizes.findLast((s) => s.part === part)?.pt;
  const pt = sizeOf("legend") ?? sizeOf("all");
  return legendSplices(t, op.legend, pt === undefined ? null : Math.round(pt * 100));
}

/** The names of its categories where the op puts them; nothing where they stand so now. */
function namesOf(t: XmlTokens, read: ChartRead, op: LookOp, index: number): XmlSplice[] | RefusalReason {
  if (op.tickLabels === undefined) return [];
  const axis = categoryAxis(read);
  if (axis === undefined)
    return invalid(`ops[${index}].tickLabels`, "the chart draws no category axis", "a chart with one");
  return tickLabelsAt(t, axis.el) === op.tickLabels ? [] : [tickLabelSplice(t, axis.el, op.tickLabels)];
}

export function planChartLook(
  w: DeckWork,
  op: LookOp,
  index: number,
  id: OpId,
): RefusalReason | null {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const u = chartUnit(r.value);
  if (u === null) return wrongUnit(r.value, "a chart", null);
  if (!pieceExpectOk(w.bound, u, op.expect))
    return mismatch(w.bound, u.anchor, op.expect, pieceLabels(w.bound, u)[0] ?? "");
  const chart = chartOf(w, u);
  if (chart === null)
    return {
      code: "chart_not_editable",
      anchor: op.anchor,
      why: "kind",
      detail: "it is a chart type this version does not read",
    };
  const t = w.plan.tokens(chart.part);
  const sizes = sizeSplices(t, chart.read, op, index);
  if (!Array.isArray(sizes)) return sizes;
  const colours = colourSplices(t, chart.read, op, index);
  if (!Array.isArray(colours)) return colours;
  const axis = axisSplices(t, chart.read, op, index);
  if (!Array.isArray(axis)) return axis;
  const stack = stackOf(t, chart.read, op, index);
  if (!Array.isArray(stack)) return stack;
  const names = namesOf(t, chart.read, op, index);
  if (!Array.isArray(names)) return names;
  const all = [...sizes, ...colours, ...axis, ...stack, ...names, ...legendOf(t, chart.read, op)];
  const places = placesAfter(t, chart.read, op, index);
  if (places !== null && "code" in places) return places;
  if (all.length === 0 && places === null)
    return { code: "no_change", index, why: "already_formatted" };
  const clash = chartClash(w, chart.part, "look", index, op.anchor);
  if (clash !== null) return clash;
  for (const s of all) w.plan.splice(chart.part, s);
  if (places !== null) w.plan.reshape(chart.part, (xml) => placeSeries(xml, places));
  w.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: null });
  return null;
}
