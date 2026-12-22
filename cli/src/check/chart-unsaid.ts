// Settings of a chart that its part leaves unsaid (core/charts/unsaid.ts). Since 3.1.4 openpyxl's files name a program of
// their own, and Excel takes what such a file leaves unsaid as on: it shows the chart with no axes and with the title and
// the legend over the bars. What it does with another program's file is not known here, so nothing is said of one.
import type { OpenDocument } from "@agentic-office/contracts";
import { listed } from "@agentic-office/service/ao/check";
import type { Unsaid } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import type { ChartFault } from "./chart-faults.ts";

/** Whether it is a file whose unsaid settings Excel takes as on. */
export function takenAsOn(doc: OpenDocument): boolean {
  const app = partXml(doc, "/docProps/app.xml" as PartName);
  return app?.ok === true && /<(?:\w+:)?Application>[^<]*compatible \/ openpyxl/iu.test(app.xml.text);
}

type Said = Pick<ChartFault, "what" | "seen" | "fix" | "rank">;

/** A legend said to lie over the plot, with no place of its own; `how`: the words that put it right in a script. */
export const legendOver = (u: Unsaid, how: string): Said | null =>
  u.legendOn ? { what: "legend over", seen: "its legend is drawn over the plot", fix: `Take \`c:overlay\` off its legend, which then stands beside the plot (${how})`, rank: 2 } : null;

/** What a person sees in Excel of the settings openpyxl left unsaid, and what puts it right; null where none is. */
export function unsaidSaid(u: Unsaid): Said | null {
  const over = [...(u.title ? ["title"] : []), ...(u.axisTitles ? ["axes' titles"] : []), ...(u.legend ? ["legend"] : [])];
  if (u.axes + over.length === 0) return null;
  const axes = u.axes === u.of ? "no axes, so nobody can read its scale or what each mark stands for" : "one of its axes missing";
  const lays = over.length === 0 ? "" : `${u.axes === 0 ? "Excel lays" : ", and lays"} its ${listed(over)} over the plot`;
  const set = [...(u.axes === 0 ? [] : ["`delete = False` on its x_axis and its y_axis"]), ...(over.length === 0 ? [] : [`\`overlay = False\` on its ${listed(over)}`])];
  return { what: "unsaid", seen: `${u.axes === 0 ? "" : `Excel draws it with ${axes}`}${lays}`, fix: `Set ${set.join(" and ")}, which the file leaves unsaid`, rank: 1 };
}
