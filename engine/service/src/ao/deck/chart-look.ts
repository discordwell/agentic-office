// What a chart's lines show of its look: the size each of its texts draws at, its own or the one it inherits, on its
// `text size:` line, each series' colour on its series line where it is one colour the folder can name: a theme
// colour (with "darker" or "lighter" where shaded) or six hex digits, and its number format on its `number format:`
// line, where its value axis starts and ends on its `value axis:` line where the file sets either, and its `stacked`
// or `100% stacked` line where its series stack, and where its categories' names stand on its `labels:` line where that is
// not next to the axis. A save writes each.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  categoryAxis,
  chartTextSizes,
  kindOfPlaces,
  placesOf,
  readChart,
  tickLabelsAt,
  valueFormatsOf,
} from "../../core/charts/index.ts";
import { partXml } from "../../core/opc/index.ts";
import { chartColours } from "../../core/pieces/chart.ts";
import type { PieceModel } from "../../core/pml/index.ts";
import { asksWords } from "../chart-series-asks.ts";
import { axisText, STACK_LINES } from "./parse-line.ts";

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
  /** Its `stacked` or `100% stacked` line; "" where its series stand side by side. */
  readonly stack: string;
  /** The `labels:` line's value, `low`; "" where its categories' names stand next to the axis, or it draws none. */
  readonly labels: string;
}

const NAMED =
  /^(?:[0-9A-F]{6}|[dl]k[12]|lt[12]|tx[12]|bg[12]|accent[1-6]|hlink|folHlink)(?:, (?:darker|lighter))?$/u;

/** A size in points as a line writes it: 18, 10.5, 18.62. */
export const ptText = (sz: number): string => String(Math.round(sz) / 100);

/** A chart piece's look; null for any other piece, or a chart whose part does not read. */
export function chartLookOf(doc: OpenDocument, p: PieceModel): ChartLook | null {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (x?.ok !== true) return null;
  const read = readChart(x.xml.tokens);
  if (read.ex || read.plots.length === 0) return null;
  const sizes = chartTextSizes(x.xml.tokens, read)
    .map((s) => `${s.part} ${ptText(s.sz)} pt`)
    .join(" · ");
  const colours = (chartColours(doc, p) ?? []).map((c) => (NAMED.test(c) ? c : null));
  const f = valueFormatsOf(x.xml.tokens, read);
  const other = (part: string, code: string | null): string[] =>
    code === null || code === f.own ? [] : [`${part} ${code}`];
  const format = [f.own, ...other("value axis", f.axis), ...other("data labels", f.labels)].join(
    " · ",
  );
  const value = read.axes.find((a) => a.kind === "value");
  const axis =
    value === undefined || (value.min === null && value.max === null)
      ? ""
      : axisText(value.min, value.max);
  const places = placesOf(x.xml.tokens, read);
  const asks = (places ?? []).map((q) => asksWords(kindOfPlaces(places ?? []), q));
  const stacked = read.plots.length > 1 && places === null ? null : (read.plots.find((q) => q.stack !== null)?.stack ?? null);
  const stack = stacked === null ? "" : STACK_LINES[stacked];
  const across = categoryAxis(read);
  const at = across === undefined ? "nextTo" : tickLabelsAt(x.xml.tokens, across.el);
  const labels = at === "nextTo" ? "" : at;
  return { sizes, colours, asks, format: format === "General" ? "" : format, axis, stack, labels };
}
