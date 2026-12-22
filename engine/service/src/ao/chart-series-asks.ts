// What a chart's line says of one of its series after its cells or values, in a workbook and on a slide alike: `as line`
// or `as area` among columns, `on second axis`, drawn against a value axis of its own at the right. Other words people
// use for the same are taken too (`as a line`, `on the secondary axis`, `on its own axis`); words that are none of
// these are named, never taken into the series' name or left out.
import type { ChartKind, ChartSeriesKind, ChartSeriesPlace } from "@agentic-office/types";

/** What a series' words ask; each undefined says nothing of it. */
export interface SeriesAsks {
  readonly as?: ChartSeriesKind;
  readonly second?: boolean;
}

const AS = /^(?:(?:drawn |shown |plotted )?as )(?:an? )?(line|column|bar|area)s?(?: (?:chart|series))?(?![\w-])/iu;
const SECOND =
  /^(?:plotted |drawn )?(?:on|against|to) (?:the |its |an? )?(?:own )?(?:(second(?:ary)?|2nd|right(?:-hand)?|own|other|separate|first|primary|left|main)(?: (?:value|vertical|y))?[ -]axis|axis 2|2nd axis)(?![\w-])/iu;
const FIRST = /^(?:first|primary|left|main)$/iu;
/** What stands between two asks. */
const BETWEEN = /^[\s,;·|]+/u;

/** A series' words: what they ask, and what of them asks nothing this reads. */
export function seriesAsks(words: string): { readonly asks: SeriesAsks; readonly left: string } {
  const asks: { as?: ChartSeriesKind; second?: boolean } = {};
  let rest = words.trim().replace(/^\((.*)\)$/u, "$1").replace(BETWEEN, "");
  for (;;) {
    const as = AS.exec(rest);
    const on = as === null ? SECOND.exec(rest) : null;
    const m = as ?? on;
    if (m === null) return { asks, left: rest.trim() };
    if (as !== null) asks.as = kindWord(as[1] ?? "");
    else asks.second = !FIRST.test(on?.[1] ?? "second");
    rest = rest.slice(m[0].length).replace(BETWEEN, "");
  }
}

const kindWord = (w: string): ChartSeriesKind => {
  const k = w.toLowerCase();
  return k === "line" || k === "area" ? k : "column";
};

/** Where a series' asks start in the words after its cells or its bare name; the words' end where there are none. */
export function asksStart(words: string): number {
  for (const m of words.matchAll(/(?:^|[\s,;])(?=\S)/gu)) {
    const at = m.index + m[0].length;
    const rest = words.slice(at);
    if (AS.test(rest) || SECOND.test(rest)) return m.index;
  }
  const comma = words.search(/,\s/u);
  return comma < 0 ? words.length : comma;
}

/** What a series' place asks for in a chart of `kind`: nothing where it is drawn as the kind on the first axis. */
export const asksOf = (kind: ChartKind, x: ChartSeriesPlace | undefined): SeriesAsks => ({
  ...(x === undefined || x.as === kind ? {} : { as: x.as }),
  ...(x?.second === true ? { second: true } : {}),
});

/** The words of a series' asks in a chart of `kind`, each in the folder's own form. */
export const asksWords = (kind: ChartKind, x: SeriesAsks): string[] => [
  ...(x.as === undefined || x.as === kind ? [] : [`as ${x.as}`]),
  ...(x.second === true ? ["on second axis"] : []),
];

const isCombining = (kind: ChartKind): kind is ChartSeriesKind => kind === "column" || kind === "line" || kind === "area";

/** The words of `name` and its like as one series, for a message. */
const said = (name: string | null): string => (name === null ? "a series" : `"${name}"`);

/**
 * Each series' place as its asks and the chart's kind give it, or why the chart cannot be drawn so, with what to write;
 * null for a chart whose series have no place to ask for, and ask none.
 */
export function placesAsked(
  kind: ChartKind,
  series: readonly { readonly name: string | null; readonly asks: SeriesAsks }[],
): readonly ChartSeriesPlace[] | null | string {
  if (!isCombining(kind)) {
    const own = kind === "bar" ? "column" : undefined;
    const asked = series.filter((s) => (s.asks.as !== undefined && s.asks.as !== own) || s.asks.second === true);
    const [one] = asked;
    if (one === undefined) return null;
    const what = kind === "bar" ? "a bar chart's bars lie, and a line does not run along them" : `a ${kind} chart draws all its series alike`;
    return `${said(one.name)}: ${what}: draw a \`column\` chart, whose series may each stand \`as line\` or \`on second axis\``;
  }
  const places = series.map((s): ChartSeriesPlace => ({ as: s.asks.as ?? kind, second: s.asks.second === true }));
  if (places.length > 0 && places.every((x) => x.second))
    return `every series stands on the second axis: leave \`on second axis\` off one at least, which the first axis is drawn for`;
  const hides = series[places.findIndex((x) => x.second && x.as === "column" && places.some((y) => !y.second && y.as === "column"))];
  if (hides !== undefined)
    return `${said(hides.name)} would stand in columns on the second axis, in front of the first axis's columns, and hide them: write it \`as line, on second axis\``;
  return places;
}
