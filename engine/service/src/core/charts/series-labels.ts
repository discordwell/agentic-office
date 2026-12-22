// The labels at the points of some of a chart's series, written or taken off (ECMA-376 Part 1, c:dLbls): the value at
// each point of a series given them, and nothing at a point, not its share, its name or a value, of one that loses them.
// A series whose plot labels every one states none of its own, so its neighbours keep theirs.
import { CHART } from "../sml/strict.ts";
import { attr, bool, kid, kids } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ChartRead } from "./model.ts";
import { AFTER_LABELS, valueLabelSplices, type LabelsAs } from "./value-labels.ts";

const SHOWS = ["showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"];

/** A c:dLbls' or c:dLbl's c:show… elements that draw something. */
const shown = (t: XmlTokens, labels: number): number[] =>
  childElements(t, labels).filter((k) => SHOWS.includes(localName(tagName(t, k))) && bool(attr(t, k, "val"), true));

/** Whether the c:dLbls of `holder`, a plot or a series, label its points, not one point alone; null where it has none. */
function drawsLabels(t: XmlTokens, holder: number): boolean | null {
  const d = kid(t, holder, "dLbls", CHART);
  return d === undefined ? null : shown(t, d).length > 0;
}

/** Whether each series of the read, in its order, has labels at its points. */
export const labelledSeries = (t: XmlTokens, read: ChartRead): boolean[] =>
  read.series.map((s) => drawsLabels(t, s.el) ?? drawsLabels(t, read.plots[s.plot]?.el ?? t.root) ?? false);

/** Every label of `holder` off: each c:show… that draws something says no. */
function offSplices(t: XmlTokens, holder: number): XmlSplice[] {
  const d = kid(t, holder, "dLbls", CHART);
  if (d === undefined) return [];
  return [d, ...kids(t, d, "dLbl", CHART)].flatMap((l) =>
    shown(t, l).map((k) => ({ ...elementRange(t, k), text: `<${tagName(t, k)} val="0"/>` })),
  );
}

/** A series' own c:dLbls that draw nothing, against its plot's that do. */
function noneSplice(t: XmlTokens, ser: number): XmlSplice {
  const c = tagName(t, ser).replace(/[^:]*$/u, "");
  const text = `<${c}dLbls>${["LegendKey", "Val", "CatName", "SerName", "Percent", "BubbleSize"].map((n) => `<${c}show${n} val="0"/>`).join("")}</${c}dLbls>`;
  const next = childElements(t, ser).find((k) => AFTER_LABELS.includes(localName(tagName(t, k))));
  const at = next === undefined ? (t.start[t.pair[ser] ?? ser] ?? 0) : elementRange(t, next).from;
  return { from: at, to: at, text };
}

/** The splices that label each series as `want` says, in the read's order; undefined leaves one as it is. */
export function seriesLabelSplices(
  t: XmlTokens,
  read: ChartRead,
  want: readonly (boolean | undefined)[],
  as: (ser: number) => LabelsAs,
): XmlSplice[] {
  const now = labelledSeries(t, read);
  return read.plots.flatMap((plot, k): XmlSplice[] => {
    const mine = read.series.flatMap((s, i) => (s.plot === k ? [{ el: s.el, now: now[i] === true, want: want[i] ?? now[i] === true }] : []));
    if (mine.every((s) => s.now === s.want)) return [];
    if (mine.every((s) => !s.want)) return [plot.el, ...mine.map((s) => s.el)].flatMap((h) => offSplices(t, h));
    return mine
      .filter((s) => s.now !== s.want)
      .flatMap((s) => {
        if (s.want) return valueLabelSplices(t, plot.el, [s.el], true, as(s.el));
        return kid(t, s.el, "dLbls", CHART) === undefined ? [noneSplice(t, s.el)] : offSplices(t, s.el);
      });
  });
}
