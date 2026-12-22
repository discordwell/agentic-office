// A chart's frame on its sheet's drawing (ECMA-376 Part 1, 20.5.2.33 twoCellAnchor): found by the relationship its
// chart names, moved by setting its corners, or removed with that relationship.
import type { Area } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { childNamed, removal } from "../refs/sheet-xml.ts";
import type { ChartModel } from "../sml/index.ts";
import { attributesOf, childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

/** The anchors of the drawing that hold the chart: its frame, with what it shows. */
function framesOf(t: XmlTokens, chart: ChartModel): number[] {
  return childElements(t, t.root).filter((k) => {
    const end = t.pair[k] ?? k;
    for (let j = k; j <= end; j++)
      if (
        localName(tagName(t, j)) === "chart" &&
        attributesOf(t, j).some((a) => localName(a.name) === "id" && a.raw === chart.rid)
      )
        return true;
    return false;
  });
}

/** The chart's frame out of its drawing and its relationship dropped: build() then removes the parts only it reached. */
export function deleteChart(plan: PartPlan, chart: ChartModel): void {
  const t = plan.tokens(chart.drawing);
  for (const f of framesOf(t, chart)) plan.splice(chart.drawing, removal(t, f));
  plan.unrelate(chart.drawing, chart.rid);
}

/**
 * The chart's two-cell anchor set over the cells of `at`, its corners on the cells' edges as a new frame's are; the
 * chart part, its series, title and look, untouched. False where its frame is anchored otherwise, by one cell or
 * absolutely, which this does not move.
 */
export function moveChart(plan: PartPlan, chart: ChartModel, at: Area): boolean {
  const t = plan.tokens(chart.drawing);
  const [frame] = framesOf(t, chart);
  if (frame === undefined || localName(tagName(t, frame)) !== "twoCellAnchor") return false;
  const from = childNamed(t, frame, "from");
  const to = childNamed(t, frame, "to");
  if (from === undefined || to === undefined) return false;
  const put = (el: number, col: number, row: number): void => {
    const name = tagName(t, el);
    const p = name.slice(0, name.length - localName(name).length);
    const kid = (name: string, v: number): string => `<${p}${name}>${v}</${p}${name}>`;
    const { from: start, to: end } = elementRange(t, el);
    plan.splice(chart.drawing, {
      from: start,
      to: end,
      text: `<${name}>${kid("col", col)}${kid("colOff", 0)}${kid("row", row)}${kid("rowOff", 0)}</${name}>`,
    });
  };
  put(from, at.left - 1, at.top - 1);
  put(to, at.right, at.bottom);
  return true;
}

/** The alternative text of the chart's frame set, or taken off for null. */
export function describeChart(plan: PartPlan, chart: ChartModel, alt: string | null): void {
  const t = plan.tokens(chart.drawing);
  const [frame] = framesOf(t, chart);
  if (frame === undefined) return;
  const shape = Array.from({ length: (t.pair[frame] ?? frame) - frame }, (_, k) => frame + k).find(
    (k) => localName(tagName(t, k)) === "cNvPr",
  );
  if (shape === undefined) return;
  const text = alt === null ? "" : escapeAttribute(alt, '"');
  const old = attributesOf(t, shape).find((a) => a.name === "descr");
  const at = t.nameEnd[shape] ?? 0;
  plan.splice(
    chart.drawing,
    old === undefined
      ? { from: at, to: at, text: text === "" ? "" : ` descr="${text}"` }
      : { from: old.valueStart, to: old.valueEnd, text },
  );
}
