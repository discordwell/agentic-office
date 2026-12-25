// Settings of a chart that its part leaves unsaid (core/charts/unsaid.ts). Since 3.1.4 openpyxl's files name a program of
// their own, and Excel takes what such a file leaves unsaid as on: it shows the chart with no axes and with the title and
// the legend over the bars. What it does with another program's file is not known here, so nothing is said of its axes.
// LibreOffice takes a data label's unsaid settings as on in every file but Office 2007's.
import type { OpenDocument } from "@agentic-office/contracts";
import { listed } from "@agentic-office/service/ao/check";
import type { Frame, LabelPart, Unsaid } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import type { ChartFault } from "./chart-faults.ts";

/** A fact of the program that wrote the file, as docProps/app.xml states it; "" where it does not. */
export function stated(doc: OpenDocument, name: "Application" | "AppVersion"): string {
  const app = partXml(doc, "/docProps/app.xml" as PartName);
  return app?.ok === true ? (new RegExp(`<(?:\\w+:)?${name}>([^<]*)<`, "u").exec(app.xml.text)?.[1] ?? "") : "";
}

/** Whether it is a file whose unsaid settings Excel takes as on. */
export const takenAsOn = (doc: OpenDocument): boolean => /compatible \/ openpyxl/iu.test(stated(doc, "Application"));

export const ofLibreOffice = (doc: OpenDocument): boolean => stated(doc, "Application").startsWith("LibreOffice");

/** Whether it is a file of Office 2007, which left out what was off. */
const of2007 = (doc: OpenDocument): boolean => /^Microsoft/iu.test(stated(doc, "Application")) && stated(doc, "AppVersion").startsWith("12.");

type Said = Pick<ChartFault, "what" | "seen" | "fix" | "rank">;

/** A legend said to lie over the plot, with no place of its own; `how`: the words that put it right in a script. */
export const legendOver = (u: Unsaid, how: string): Said | null =>
  u.legendOn ? { what: "legend over", seen: "its legend is drawn over the plot", fix: `Take \`c:overlay\` off its legend, which then stands beside the plot (${how})`, rank: 2 } : null;

/** The titles of its axes, each axis as openpyxl calls it: "the title of its y_axis". */
function titlesOf(axes: Unsaid["axisTitles"]): string[] {
  if (axes.length === 0) return [];
  return [axes.includes("more") ? "its axes' titles" : `the ${axes.length === 1 ? "title" : "titles"} of its ${axes.map((a) => `${a}_axis`).toSorted().join(" and its ")}`];
}

/** The size openpyxl gives a chart that is put on a sheet, once more too: 15 by 7.5 cm, in points. */
const [WIDE, HIGH] = [425.2, 212.6];
const sizedBy = ({ w, h }: Frame): boolean => Math.abs(w - WIDE) < 3 && Math.abs(h - HIGH) < 3;

/** What a person sees in Excel of the settings openpyxl left unsaid, and what puts it right; null where none is.
 *  `frame`: the chart's own size, which it loses where a script sets them by putting the chart on its sheet again. */
export function unsaidSaid(u: Unsaid, frame: Frame | null): Said | null {
  const over = [...(u.title ? ["its title"] : []), ...(u.legend ? ["its legend"] : []), ...titlesOf(u.axisTitles)];
  if (u.axes + over.length === 0) return null;
  const axes = u.axes === u.of ? "no axes, so nobody can read its scale or what each mark stands for" : "one of its axes missing";
  const lays = over.length === 0 ? "" : `${u.axes === 0 ? "Excel lays" : ", and lays"} ${listed(over)} over the plot`;
  const set = [...(u.axes === 0 ? [] : ["`delete = False` on its x_axis and its y_axis"]), ...(over.length === 0 ? [] : [`\`overlay = False\` on ${listed(over)}`])];
  const stay = frame === null || sizedBy(frame) ? "" : ". In the saved file set them on the chart in `ws._charts` and leave it there: `add_chart` once more makes it 15 by 7.5 cm";
  return { what: "unsaid", seen: `${u.axes === 0 ? "" : `Excel draws it with ${axes}`}${lays}`, fix: `Set ${set.join(" and ")}, which the file leaves unsaid${stay}`, rank: 1 };
}

const BESIDE: Readonly<Record<LabelPart, string>> = { showSerName: "the series' name", showCatName: "the category", showLegendKey: "the legend's key", showPercent: "its share" };

/** Labels meant to show the value that show more; null where each says what it shows, or its file is read so. */
export function labelsUnsaid(u: Unsaid, doc: OpenDocument): Said | null {
  const { unsaid, seen } = u.labels;
  if (seen.length === 0 || of2007(doc)) return null;
  return {
    what: "labels unsaid",
    seen: `its labels show ${listed(seen.map((n) => BESIDE[n]))} beside each value, as LibreOffice draws what a file leaves unsaid`,
    fix: `Set ${listed(unsaid.map((n) => `\`${n}\``))} to False in its data labels`,
    rank: 2,
  };
}
