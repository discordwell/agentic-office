// What a chart's line says of one of its series after its cells or values, in a workbook and on a slide alike: `as line`
// or `as area` among columns, `on second axis`, drawn against a value axis of its own at the right, `data labels` or
// `no data labels`, its values written at its points, and `colour accent2`. Other words people use for the same are taken too (`as a line`, `on the secondary axis`, `on its own axis`); words that are none of
// these are named, never taken into the series' name or left out.
import type { ChartKind, ChartSeriesKind, ChartSeriesPlace } from "@agentic-office/types";

/** What a series' words ask; each undefined says nothing of it. */
export interface SeriesAsks {
  readonly as?: ChartSeriesKind;
  readonly second?: boolean;
  readonly labels?: boolean;
  /** A colour as typed: a theme colour's name, or six hex digits. */
  readonly colour?: string;
}

const AS = /^(?:(?:drawn |shown |plotted )?as )(?:an? )?(line|column|bar|area)s?(?: (?:chart|series))?(?![\w-])/iu;
const SECOND =
  /^(?:plotted |drawn )?(?:on|against|to) (?:the |its |an? )?(?:own )?(?:(second(?:ary)?|2nd|right(?:-hand)?|own|other|separate|first|primary|left|main)(?: (?:value|vertical|y))?[ -]axis|axis 2|2nd axis)(?![\w-])/iu;
const FIRST = /^(?:first|primary|left|main)$/iu;
const LABELS = /^(?:(no|without) |with )?(?:data|value) labels?(?:: ?(on|off|none|yes|no))?(?![\w-])/iu;
const COLOUR = /^(?:in )?colou?r(?:ed)?:? #?((?:[0-9a-f]{6}|[a-z]+[1-6]?)(?:, (?:darker|lighter))?)(?![\w-])/iu;
/** What stands between two asks. */
const BETWEEN = /^[\s,;·|]+/u;

/** A series' words: what they ask, and what of them asks nothing this reads. */
export function seriesAsks(words: string): { readonly asks: SeriesAsks; readonly left: string } {
  let asks: SeriesAsks = {};
  let rest = words.trim().replace(/^\((.*)\)$/u, "$1").replace(BETWEEN, "");
  for (;;) {
    const next = askAt(rest);
    if (next === null) return { asks, left: rest.trim() };
    asks = { ...asks, ...next.ask };
    rest = rest.slice(next.length).replace(BETWEEN, "");
  }
}

/** The ask the words start with, and how many of them say it. */
function askAt(words: string): { readonly ask: SeriesAsks; readonly length: number } | null {
  const [as, on, labels, colour] = [AS, SECOND, LABELS, COLOUR].map((re) => re.exec(words));
  if (as != null) return { ask: { as: kindWord(as[1] ?? "") }, length: as[0].length };
  if (on != null) return { ask: { second: !FIRST.test(on[1] ?? "second") }, length: on[0].length };
  if (labels != null) return { ask: { labels: labels[1] === undefined && !/^(?:off|none|no)$/iu.test(labels[2] ?? "") }, length: labels[0].length };
  return colour == null ? null : { ask: { colour: colour[1] ?? "" }, length: colour[0].length };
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
    if (askAt(rest) !== null) return m.index;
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
  ...(x.labels === undefined ? [] : [x.labels ? "data labels" : "no data labels"]),
  ...(x.colour === undefined ? [] : [`colour ${x.colour}`]),
];

/** A colour typed for a series as a save sends it: hex upper case, or the theme colour's name; null for other words. */
export function seriesColour(words: string): string | null {
  const m = /^#?(?:([0-9a-f]{6})|(dk1|lt1|dk2|lt2|tx1|tx2|bg1|bg2|accent[1-6]))$/iu.exec(words.trim());
  return m === null ? null : (m[1]?.toUpperCase() ?? m[2]?.toLowerCase() ?? null);
}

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
