// What a chart's lines show of its look: the size each of its texts draws at, its own or the one it inherits, on its
// `text size:` line, each series' colour on its series line where it is one colour the folder can name: a theme
// colour (with "darker" or "lighter" where shaded) or six hex digits, and its number format on its `number format:`
// line, where its value axis starts and ends on its `value axis:` line where the file sets either, and its `stacked`
// or `100% stacked` line where its series stack, its `data labels` where its points are labelled, its `gridlines:` where
// they are others than its values', where its categories' names stand on its `labels:` line where that is not next to the
// axis, and the colour of its words on its `text colour:` line where they have one plain colour that is not the text's. A
// save writes each. And its words that stand on its ground, for a check of how they read there.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  categoryAxis,
  CHART,
  chartTextSizes,
  firstAtOf,
  gridlinesOf,
  groundFill,
  groundTexts,
  kindOfPlaces,
  labelledSeries,
  oneInk,
  placesOf,
  readChart,
  secondValueAxis,
  tickLabelsAt,
  valueFormatsOf,
  type ChartAxis,
  type GroundText,
} from "../../core/charts/index.ts";
import { partXml, relationshipsOf } from "../../core/opc/index.ts";
import { chartColours } from "../../core/pieces/chart.ts";
import { readColorMap, type ColorMap, type Fill, type PieceModel } from "../../core/pml/index.ts";
import { attr, int, kid } from "../../core/sml/xml.ts";
import type { XmlTokens } from "../../core/xml/tokenize.ts";
import { asksOf, asksWords } from "../chart-series-asks.ts";
import { endsText, GRIDLINES } from "../chart-settings.ts";
import { STACK_LINES } from "./parse-line.ts";

export interface ChartLook {
  /** The `text size:` line's value, "title 18 pt · value axis 10 pt"; "" for a chart with no text. */
  readonly sizes: string;
  /** Each shown series' colour, in the order of its lines; null where it has none the folder names. */
  readonly colours: readonly (string | null)[];
  /** What each series is drawn as beside its chart's kind, `as line`, `on second axis`, in the order of its lines. */
  readonly asks: readonly (readonly string[])[];
  /**
   * The `number format:` line's value: the values' own code, then the value axis's and the data labels' where they
   * draw in another, "General · value axis #,##0"; "" for General throughout.
   */
  readonly format: string;
  /** The `value axis:` line's value, `0 to auto`; "" where the application sets both ends, or it has no value axis. */
  readonly axis: string;
  /** The `second value axis:` line's value, as `axis`. */
  readonly second: string;
  /** The `gridlines:` line's value, `none`; "" where they run from its values alone, or it has no axes. */
  readonly gridlines: string;
  /** Whether a `data labels` line stands: each point of every series is labelled. */
  readonly values: boolean;
  /** Its `stacked` or `100% stacked` line; "" where its series stand side by side. */
  readonly stack: string;
  /** The `first at` line's end of a bar chart, `bottom`; "" for any other chart. */
  readonly firstAt: string;
  /** The `labels:` line's value, `low`; "" where its categories' names stand next to the axis, or it draws none. */
  readonly labels: string;
  /** The `text colour:` line's value; "" where its words draw in the text's colour tx1, a shade or several colours. */
  readonly ink: string;
}

const NAMED =
  /^(?:[0-9A-F]{6}|[dl]k[12]|lt[12]|tx[12]|bg[12]|accent[1-6]|hlink|folHlink)(?:, (?:darker|lighter))?$/u;

/** A size in points as a line writes it: 18, 10.5, 18.62. */
export const ptText = (sz: number): string => String(Math.round(sz) / 100);

/** A chart piece's part and what it reads as; null for any other piece, or a chart whose part does not read. */
function chartRead(doc: OpenDocument, p: PieceModel) {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (part === undefined || x?.ok !== true) return null;
  const read = readChart(x.xml.tokens);
  return read.ex || read.plots.length === 0 ? null : { part, t: x.xml.tokens, read };
}

/** The words of a chart that stand on its ground, the fill of that, and the colour map the chart names in the slide's place. */
export interface ChartWords {
  readonly texts: readonly GroundText[];
  readonly fill: Fill;
  readonly map: ColorMap | null;
}

/** The last of the chart styles (c:style) whose words, where nothing states their colour, are dark. */
const DARK_WORDS = 40;

function styleOf(t: XmlTokens): number {
  const style = kid(t, t.root, "style", CHART);
  return (style === undefined ? null : int(attr(t, style, "val"))) ?? 2;
}

/** A chart piece's words on its ground; null where the chart draws in a theme of its own, or does not say their colour. */
export function chartWords(doc: OpenDocument, p: PieceModel): ChartWords | null {
  const c = chartRead(doc, p);
  if (c === null || relationshipsOf(doc, c.part).some((r) => r.type.endsWith("/themeOverride"))) return null;
  const texts = groundTexts(c.t, c.read, chartTextSizes(c.t, c.read));
  if (styleOf(c.t) > DARK_WORDS && texts.some((x) => x.colour === null)) return null;
  return { texts, fill: groundFill(c.t), map: readColorMap(c.t, kid(c.t, c.t.root, "clrMapOvr", CHART)) };
}

/** A chart piece's look; null for any other piece, or a chart whose part does not read. `most`: the series it names colours of. */
export function chartLookOf(doc: OpenDocument, p: PieceModel, most?: number): ChartLook | null {
  const c = chartRead(doc, p);
  if (c === null) return null;
  const { t, read } = c;
  const texts = chartTextSizes(t, read);
  const sizes = texts
    .map((s) => `${s.part} ${ptText(s.sz)} pt`)
    .join(" · ");
  const colours = (chartColours(doc, p, most) ?? []).map((c) => (NAMED.test(c) ? c : null));
  const f = valueFormatsOf(t, read);
  const other = (part: string, code: string | null): string[] =>
    code === null || code === f.own ? [] : [`${part} ${code}`];
  const format = [f.own, ...other("value axis", f.axis), ...other("data labels", f.labels)].join(
    " · ",
  );
  const ends = (a: ChartAxis | null | undefined): string => (a == null || (a.min === null && a.max === null) ? "" : endsText(a.min, a.max));
  const axis = ends(read.axes.find((a) => a.kind === "value"));
  const second = ends(secondValueAxis(t, read));
  const places = placesOf(t, read);
  const labelled = labelledSeries(t, read);
  const values = labelled.length > 0 && labelled.every((on) => on);
  const kind = kindOfPlaces(places ?? []);
  const asks = labelled.map((on, i) => asksWords(kind, { ...asksOf(kind, places?.[i]), ...(on && !values ? { labels: true } : {}) }));
  const lines = gridlinesOf(t, read);
  const stacked = read.plots.length > 1 && places === null ? null : (read.plots.find((q) => q.stack !== null)?.stack ?? null);
  const stack = stacked === null ? "" : STACK_LINES[stacked];
  const across = categoryAxis(read);
  const at = across === undefined ? "nextTo" : tickLabelsAt(t, across.el);
  const labels = at === "nextTo" ? "" : at;
  const gridlines = lines === null || lines === GRIDLINES[0] ? "" : lines;
  const ink = oneInk(groundTexts(t, read, texts));
  const firstAt = firstAtOf(t, read) ?? "";
  return { sizes, colours, asks, format: format === "General" ? "" : format, axis, second, gridlines, values, stack, firstAt, labels, ink };
}
