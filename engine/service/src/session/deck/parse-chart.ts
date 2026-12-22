// deck.chart's input as deck ops: an op with `chart` changes that chart's data, or with `sizes`, `seriesColours`,
// `valueAxis`, `stack`, `legend`, `tickLabels` and `textColour` its look; one with `add` makes a new chart on `slide`, in its empty placeholder `into` or at
// `x` `y` `w` `h` in inches, its bars stacked where `stack` says. A category sent as a number is its text.
import type { DeckChartInput } from "@agentic-office/contracts";
import type { Box, DeckChartOp } from "@agentic-office/types";
import { anchorOf, issue, lengthAt, need, type ParseKit } from "./parse-kit.ts";

type Item = DeckChartInput["ops"][number];

function boxOf(k: ParseKit, o: Item, i: number): Box | null {
  const given = [o.x, o.y, o.w, o.h].filter((v) => v !== undefined).length;
  if (given === 0) return null;
  if (given < 4)
    throw issue(`ops[${i}]`, "a place needs all of x, y, w and h", "x, y, w and h in inches");
  return {
    x: lengthAt(k, o.x ?? 0, `ops[${i}].x`),
    y: lengthAt(k, o.y ?? 0, `ops[${i}].y`),
    w: lengthAt(k, o.w ?? 0, `ops[${i}].w`),
    h: lengthAt(k, o.h ?? 0, `ops[${i}].h`),
  };
}

function addOp(k: ParseKit, o: Item, i: number, kind: NonNullable<Item["add"]>): DeckChartOp {
  const box = boxOf(k, o, i);
  if (o.colours !== undefined)
    throw issue(`ops[${i}].colours`, "colours with add", "a new chart takes the deck's colours");
  if (o.order !== undefined)
    throw issue(`ops[${i}].order`, "order with add", "the series in the order to draw them");
  if (o.valueAxis !== undefined)
    throw issue(`ops[${i}].valueAxis`, "valueAxis with add", "valueAxis on the chart once made");
  if (o.legend !== undefined)
    throw issue(`ops[${i}].legend`, "legend with add", "legend on the chart once made");
  if (o.tickLabels !== undefined)
    throw issue(`ops[${i}].tickLabels`, "tickLabels with add", "tickLabels on the chart once made");
  if (o.dress !== undefined || o.seriesLabels !== undefined)
    throw issue(`ops[${i}].dress`, "dress or seriesLabels with add", "each on the chart once made");
  if (o.textColour !== undefined)
    throw issue(`ops[${i}].textColour`, "textColour with add", "textColour on the chart once made");
  if (box !== null && o.into !== undefined)
    throw issue(`ops[${i}].into`, "both into and a place", "into, or x, y, w and h");
  return {
    op: "add_chart",
    kind,
    slide: anchorOf(k, need(o.slide, `ops[${i}].slide`, "the slide's anchor")),
    into: o.into ?? null,
    box,
    title: o.title ?? null,
    categories: need(o.categories, `ops[${i}].categories`, "the chart's categories").map((c) =>
      String(c),
    ),
    series: need(o.series, `ops[${i}].series`, 'one or more {"name":…,"values":[…]}'),
    alt: o.alt ?? null,
    numberFormat: o.numberFormat ?? null,
    ...(o.stack == null ? {} : { stack: o.stack }),
    ...(o.seriesPlaces === undefined ? {} : { places: o.seriesPlaces }),
    ...(o.axes === undefined ? {} : { axes: o.axes }),
  };
}

/** ST_TextFontSize (ECMA-376 Part 1): 1 to 4000 points. */
const POINTS = { min: 1, max: 4000 };
const COLOUR = /^(?:[0-9A-Fa-f]{6}|[dl]k[12]|lt[12]|tx[12]|bg[12]|accent[1-6]|hlink|folHlink)$/u;

/** A colour as an op takes it, a theme colour by its name or six hex digits, else an issue at `path`. */
function colourAt(colour: string, path: string): string {
  if (!COLOUR.test(colour))
    throw issue(path, `"${colour}"`, "six hex digits, or a theme colour such as accent1");
  return /^[0-9A-Fa-f]{6}$/u.test(colour) ? colour.toUpperCase() : colour;
}

/** Where a value axis starts and ends: finite numbers, the start below the end where both are set. */
function axisOf(o: Item, i: number): { min: number | null; max: number | null } | undefined {
  const a = o.valueAxis;
  if (a === undefined) return undefined;
  const bad = [a.min, a.max].some((v) => v !== null && !Number.isFinite(v));
  if (bad || (a.min !== null && a.max !== null && a.min >= a.max))
    throw issue(
      `ops[${i}].valueAxis`,
      `min ${String(a.min)}, max ${String(a.max)}`,
      "a start below the end, each a number or null for the application's own",
    );
  return { min: a.min, max: a.max };
}

/** A chart's look: its texts' sizes, its series' colours, its value axis's ends, its stacking and its legend, never
 * beside its data. */
function lookOp(k: ParseKit, o: Item, i: number, chart: string): DeckChartOp {
  const stray = (
    ["slide", "into", "x", "y", "w", "h", "title", "alt", "categories", "series", "remove"] as const
  ).find((f) => o[f] !== undefined);
  if (stray !== undefined || o.colours !== undefined || o.order !== undefined || o.numberFormat !== undefined)
    throw issue(
      `ops[${i}].${stray ?? (o.colours === undefined ? "numberFormat" : "colours")}`,
      "a chart's data beside its look",
      "sizes, seriesColours, seriesPlaces, valueAxis, stack, legend, tickLabels, textColour, dress and seriesLabels in an op of their own",
    );
  const axis = axisOf(o, i);
  const sizes = o.sizes ?? [];
  sizes.forEach((s, j) => {
    if (!(s.pt >= POINTS.min && s.pt <= POINTS.max))
      throw issue(`ops[${i}].sizes[${j}].pt`, String(s.pt), "a size of 1 to 4000 points");
  });
  const colours = (o.seriesColours ?? []).map((c, j) => ({
    series: c.series,
    colour: colourAt(c.colour, `ops[${i}].seriesColours[${j}].colour`),
  }));
  return {
    op: "chart_look",
    anchor: anchorOf(k, chart),
    expect: need(o.expect, `ops[${i}].expect`, "the chart's title as a read shows it"),
    sizes: sizes.map((s) => ({ part: s.part, pt: Math.round(s.pt * 100) / 100 })),
    colours,
    ...(o.seriesPlaces === undefined ? {} : { places: o.seriesPlaces }),
    ...(axis === undefined ? {} : { axis }),
    ...(o.stack === undefined ? {} : { stack: o.stack }),
    ...(o.legend === undefined ? {} : { legend: o.legend }),
    ...(o.tickLabels === undefined ? {} : { tickLabels: o.tickLabels }),
    ...(o.dress === undefined ? {} : { dress: o.dress }),
    ...(o.seriesLabels === undefined ? {} : { labels: o.seriesLabels }),
    ...(o.textColour === undefined ? {} : { ink: colourAt(o.textColour, `ops[${i}].textColour`) }),
  };
}

function dataOp(k: ParseKit, o: Item, i: number, chart: string): DeckChartOp {
  const stray = (["slide", "into", "x", "y", "w", "h", "title", "alt"] as const).find(
    (f) => o[f] !== undefined,
  );
  if (stray !== undefined)
    throw issue(
      `ops[${i}].${stray}`,
      `${stray} with chart`,
      "categories, series and remove; a chart's title and alt text change with doc.edit",
    );
  if (
    o.categories === undefined &&
    o.series === undefined &&
    o.remove === undefined &&
    o.order === undefined &&
    o.after === undefined &&
    o.numberFormat === undefined
  )
    throw issue(`ops[${i}]`, "nothing to change", "series, categories, remove, order or numberFormat");
  return {
    op: "chart_data",
    anchor: anchorOf(k, chart),
    expect: need(o.expect, `ops[${i}].expect`, "the chart's title as a read shows it"),
    ...(o.categories === undefined ? {} : { categories: o.categories.map((c) => String(c)) }),
    series: o.series ?? [],
    remove: o.remove ?? [],
    ...(o.inPlace === undefined ? {} : { inPlace: o.inPlace }),
    ...(o.colours === undefined ? {} : { colours: o.colours }),
    ...(o.order === undefined ? {} : { order: o.order }),
    ...(o.after === undefined ? {} : { after: o.after }),
    ...(o.numberFormat === undefined ? {} : { numberFormat: o.numberFormat }),
  };
}

export function chartOps(k: ParseKit, input: DeckChartInput): DeckChartOp[] {
  return input.ops.map((o, i) => {
    if ((o.chart === undefined) === (o.add === undefined))
      throw issue(
        `ops[${i}]`,
        "an op is exactly one of chart and add",
        '{"chart":…} or {"add":"column",…}',
      );
    if (o.add !== undefined) return addOp(k, o, i, o.add);
    const looks = [o.sizes, o.seriesColours, o.seriesPlaces, o.valueAxis, o.stack, o.legend, o.tickLabels, o.textColour, o.dress, o.seriesLabels];
    const look = looks.some((v) => v !== undefined);
    return look ? lookOp(k, o, i, o.chart ?? "") : dataOp(k, o, i, o.chart ?? "");
  });
}
