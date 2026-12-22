// A changed worksheet chart's series (ECMA-376 Part 1): each stands for the one of the chart that draws the same cells,
// else that has the same cell for its name, else the next one left over, or, where the chart is led on so that every one
// would move, the one at its place (newInPlace); it has its name, categories and values set in place with every other
// child, its look among them, kept. Series in another order go there whole
// (core/charts/series-order.ts); one the chart no longer draws is cut, and one past the old count is added.
import type { ChartKind } from "@agentic-office/types";
import {
  asKept,
  catXml,
  inNewOrder,
  looksMoved,
  nameXml,
  newInPlace,
  seriesXml,
  valXml,
  xValXml,
  yValXml,
  type LooksBy,
  type NewCategories,
  type NewChart,
  type NewSeries,
} from "../charts/index.ts";
import { attrAt, childNamed, removal, textOf } from "../refs/sheet-xml.ts";
import { attributesOf, childElements, elementRange, localName, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

export const prefixOf = (t: XmlTokens, el: number): string => {
  const name = tagName(t, el);
  return name.slice(0, name.length - localName(name).length);
};
/** The prefix the part's root binds to DrawingML, or null. */
const drawingPrefix = (t: XmlTokens): string | null => {
  const a = attributesOf(t, t.root).find((x) => x.name.startsWith("xmlns:") && x.raw === A);
  return a === undefined ? null : `${a.name.slice("xmlns:".length)}:`;
};

/** The cells a series' name or values come from, as one form of the reference; null where they are no cells. */
function refIn(t: XmlTokens, ser: number, local: string): string | null {
  const holder = childNamed(t, ser, local);
  const ref = childElements(t, holder ?? ser).find((k) => /^(?:str|num)Ref$/u.test(localName(tagName(t, k))));
  const f = ref === undefined ? undefined : childNamed(t, ref, "f");
  return holder === undefined || f === undefined ? null : plainRef(textOf(t, f)?.text ?? "");
}
const plainRef = (ref: string): string => ref.replace(/[$']/gu, "").toLowerCase();

/** Which of the chart's series each of the edit's stands for, and what their looks went by where one that stays moved. */
export interface SeriesFrom {
  /** For each series the edit wants, the chart's, from 0; null for one past the old count. */
  readonly from: readonly (number | null)[];
  readonly looks: LooksBy | null;
}

export function seriesFrom(
  t: XmlTokens,
  sers: readonly number[],
  want: readonly NewSeries[] | undefined,
): SeriesFrom {
  if (want === undefined) return { from: [...sers.keys()], looks: null };
  const free = new Set(sers.keys());
  const at = want.map((): number | null => null);
  const take = (of: (s: NewSeries) => string | null, had: (ser: number) => string | null): void =>
    want.forEach((s, j) => {
      const ref = at[j] === null ? of(s) : null;
      const i = ref === null ? undefined : [...free].find((k) => had(sers[k] ?? 0) === plainRef(ref));
      if (i === undefined) return;
      at[j] = i;
      free.delete(i);
    });
  take(
    (s) => s.values.ref,
    (ser) => refIn(t, ser, "val") ?? refIn(t, ser, "yVal"),
  );
  take(
    (s) => s.name?.ref ?? null,
    (ser) => refIn(t, ser, "tx"),
  );
  if (newInPlace(at, sers.length)) return { from: [...sers.keys()], looks: "place" };
  const left = [...free];
  const from = at.map((i) => i ?? left.shift() ?? null);
  return { from, looks: looksMoved(from) ? "name" : null };
}

/** A series' children that come after its name, in any chart type's order (ECMA-376 Part 1). */
const AFTER_NAME = [
  "spPr",
  "invertIfNegative",
  "marker",
  "explosion",
  "dPt",
  "dLbls",
  "trendline",
  "errBars",
  "cat",
  "val",
  "xVal",
  "yVal",
];

/** One existing series with its name, categories and values set; its other children, its look among them, kept. A
 * scatter's categories and values are its c:xVal and c:yVal. */
function rewriteSer(
  t: XmlTokens,
  ser: number,
  scatter: boolean,
  s: NewSeries | undefined,
  cat: NewCategories | null | undefined,
): XmlSplice[] {
  const p = prefixOf(t, t.root);
  const put = (local: string, text: string, before: readonly string[]): XmlSplice[] => {
    const old = childNamed(t, ser, local);
    if (old !== undefined) return [{ ...elementRange(t, old), text }];
    if (text === "") return [];
    const next = childElements(t, ser).find((k) => before.includes(localName(tagName(t, k))));
    const to = next === undefined ? (t.start[t.pair[ser] ?? ser] ?? 0) : elementRange(t, next).from;
    return [{ from: to, to, text }];
  };
  const [catTag, valTag] = scatter ? ["xVal", "yVal"] : ["cat", "val"];
  const values = s === undefined ? "" : scatter ? yValXml(p, s.values) : valXml(p, s.values);
  return [
    ...(s === undefined ? [] : put("tx", nameXml(p, s.name), AFTER_NAME)),
    ...(cat === undefined ? [] : put(catTag, scatter ? xValXml(p, cat) : catXml(p, cat), [valTag])),
    ...(s === undefined ? [] : put(valTag, values, ["shape", "smooth", "extLst"])),
  ];
}

/** Each kept series' c:order set to its place, where the file has another. */
function placed(t: XmlTokens, sers: readonly number[], from: readonly (number | null)[]): XmlSplice[] {
  return from.flatMap((i, place) => {
    const order = i === null ? undefined : childNamed(t, sers[i] ?? 0, "order");
    if (order === undefined || attrAt(t, order, "val")?.value === String(place)) return [];
    return [{ ...elementRange(t, order), text: `<${prefixOf(t, t.root)}order val="${place}"/>` }];
  });
}

/** The plot's series as the edit wants them, with `plotted`, what else it writes in the plot; `from` is SeriesFrom's. */
export function seriesSplices(
  t: XmlTokens,
  { plot, sers, from }: { readonly plot: number; readonly sers: readonly number[]; readonly from: readonly (number | null)[] },
  e: { readonly series?: readonly NewSeries[]; readonly categories?: NewCategories | null },
  as: {
    readonly kind: ChartKind;
    readonly themed: boolean;
    /** What a series added to a chart takes of how the chart writes its values. */
    readonly labels: Pick<NewChart, "labels" | "numberFormat" | "stack">;
    /** The c:idx of `n` series added, whose colours are told from the chart's (charts/series-look.ts). */
    readonly fresh: (n: number) => number[];
  },
  plotted: readonly XmlSplice[],
): XmlSplice[] {
  const p = prefixOf(t, t.root);
  const paint = { themed: as.themed, p, a: drawingPrefix(t) };
  const idxs = as.fresh(from.filter((i) => i === null).length);
  const now = from.map((i, order): number | string => {
    const s = e.series?.[order];
    if (i !== null || s === undefined) return sers[i ?? 0] ?? 0;
    return seriesXml(as.kind, { idx: idxs.shift() ?? order, order }, s, e.categories ?? null, paint, as.labels);
  });
  const splices = [
    ...plotted,
    ...(e.series === undefined ? [] : placed(t, sers, from)),
    ...from.flatMap((i, j) =>
      i === null ? [] : rewriteSer(t, sers[i] ?? 0, as.kind === "scatter", e.series?.[j], e.categories),
    ),
  ];
  // A chart of several plots draws its series by their c:order, wherever each stands.
  const one = sers.every((ser) => t.parent[ser] === plot);
  if (one && !asKept(from)) return inNewOrder(t, sers, now, splices);
  const last = sers.filter((ser) => t.parent[ser] === plot).toSorted((a, b) => a - b).at(-1);
  const at = last === undefined ? (t.start[plot + 1] ?? 0) : elementRange(t, last).to;
  const added = now.filter((x) => typeof x === "string").join("");
  return [
    ...splices,
    ...sers.filter((ser) => !now.includes(ser)).map((ser) => removal(t, ser)),
    ...(added === "" ? [] : [{ from: at, to: at, text: added }]),
  ];
}
