// What a reader sees of a chart a batch added or changed, read back from its part as written: its axis titles, the
// value axis's number format, its first categories in the order it draws them, how many values fall below zero, and
// whether the category labels sit at the bottom, clear of bars that go down.
import type { ChartSees, OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { ChartRead } from "../charts/model.ts";
import { readChart } from "../charts/read.ts";
import { partXml } from "../opc/index.ts";
import { CHART } from "../sml/strict.ts";
import { attr, kid } from "../sml/xml.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

/** The categories a receipt names, in the order drawn. */
const FIRST = 3;

/** The format the value axis shows: the code it names, else the values' own when it is linked to them. */
function valuesAs(t: XmlTokens, read: ChartRead): string | null {
  const val = read.axes.find((a) => a.kind === "value");
  if (val === undefined) return null;
  const fmt = kid(t, val.el, "numFmt", CHART);
  const fixed =
    fmt !== undefined && attr(t, fmt, "sourceLinked") === "0" ? attr(t, fmt, "formatCode") : null;
  const code = fixed ?? read.series[0]?.values.formatCode ?? "General";
  return code === "General" ? null : code;
}

function axesOf(read: ChartRead): ChartSees["axes"] {
  const cat = read.axes.find((a) => a.kind === "category" || a.kind === "date");
  const val = read.axes.find((a) => a.kind === "value");
  if (cat === undefined && val === undefined) return null;
  return { categories: cat?.title?.text ?? null, values: val?.title?.text ?? null };
}

const belowZero = (read: ChartRead): number =>
  read.series.reduce(
    (n, s) => n + s.values.points.filter((v) => typeof v === "number" && v < 0).length,
    0,
  );

export function seesOf(doc: OpenDocument, part: PartName): ChartSees | null {
  const x = partXml(doc, part);
  if (x === undefined || !x.ok) return null;
  const t = x.xml.tokens;
  const read = readChart(t);
  const cats = (read.series[0]?.categories.points ?? []).map((p) => (p === null ? "" : String(p)));
  const cat = read.axes.find((a) => a.kind === "category" || a.kind === "date");
  const lbl = cat === undefined ? undefined : kid(t, cat.el, "tickLblPos", CHART);
  return {
    axes: axesOf(read),
    valuesAs: valuesAs(t, read),
    first: cats.slice(0, FIRST),
    categories: cats.length,
    below: belowZero(read),
    labelsLow: lbl !== undefined && attr(t, lbl, "val") === "low",
  };
}
