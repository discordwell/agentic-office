// chart_look: a chart's text sizes and its series' colours, written in the chart's own part as PowerPoint writes them:
// a size on each element of its part (core/charts/text-sizes.ts), a series' colour as its own fill, a line's in its
// a:ln, a theme colour as a scheme colour so it follows the theme. A part the chart does not draw or a series it does
// not hold is refused with what it has, and so is a series' colour where a plot draws one per point.
import type { RefusalReason } from "@agentic-office/contracts";
import type { ChartTextPart, DeckChartOp, OpId } from "@agentic-office/types";
import {
  A,
  boundPrefix,
  chartTextSizes,
  keptColour,
  LINE_PLOTS,
  perPoint,
  textSizeSplices,
  type ChartRead,
} from "../charts/index.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { tagName } from "../xml/access.ts";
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

/** Each part's size the op asks for, the last for a part named twice; one equal to its size now writes nothing. */
function sizeSplices(
  t: XmlTokens,
  read: ChartRead,
  op: LookOp,
  index: number,
): XmlSplice[] | RefusalReason {
  const have = chartTextSizes(t, read);
  const asked = new Map<ChartTextPart, { pt: number; j: number }>();
  op.sizes.forEach((s, j) => asked.set(s.part, { pt: s.pt, j }));
  const out: XmlSplice[] = [];
  for (const [part, { pt, j }] of asked) {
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
    out.push(...keptColour(t, s.el, LINE_PLOTS.has(plot.local), xml, x));
  }
  return out;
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
  if (sizes.length + colours.length === 0)
    return { code: "no_change", index, why: "already_formatted" };
  const clash = chartClash(w, chart.part, "look", index, op.anchor);
  if (clash !== null) return clash;
  for (const s of [...sizes, ...colours]) w.plan.splice(chart.part, s);
  w.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: null });
  return null;
}
