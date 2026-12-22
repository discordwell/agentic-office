// Settings of a chart that its part leaves unsaid (core/charts/unsaid.ts). Excel and PowerPoint take one that is not
// there as on, but in a file that says it is from Office 2007 or older, which left out what was off. openpyxl writes none
// of them, and since 3.1.4 its files name a program of their own, so Excel shows its charts with no axes and with the
// title and the legend over the bars.
import type { OpenDocument } from "@agentic-office/contracts";
import { listed } from "@agentic-office/service/ao/check";
import type { Unsaid } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";

/** The first version of Office that writes each setting itself. */
const SAYS_ALL = 14;

/** Whose file it is, where an unsaid setting is taken as on: openpyxl's or a newer Office's; null for another. */
export function takenAsOn(doc: OpenDocument): "openpyxl" | "office" | null {
  const app = partXml(doc, "/docProps/app.xml" as PartName);
  const text = app?.ok === true ? app.xml.text : "";
  const said = (name: string): string => new RegExp(`<(?:\\w+:)?${name}>([^<]*)<`, "u").exec(text)?.[1] ?? "";
  if (/compatible \/ openpyxl/iu.test(said("Application"))) return "openpyxl";
  const office = /^Microsoft (?:Office |Macintosh )?(?:Excel|PowerPoint)$/u.test(said("Application"));
  return office && Number.parseInt(said("AppVersion"), 10) >= SAYS_ALL ? "office" : null;
}

/** What a person sees of them, and what puts it right; null where nothing is unsaid. */
export function unsaidSaid(u: Unsaid, by: "openpyxl" | "office", program: "Excel" | "PowerPoint"): { readonly seen: string; readonly fix: string } | null {
  const over = [...(u.title ? ["its title"] : []), ...(u.axisTitles ? ["its axis titles"] : []), ...(u.legend ? ["its legend"] : [])];
  if (u.axes + over.length === 0) return null;
  const axes = u.axes === u.of ? "no axes, so nobody can read its scale or what each mark stands for" : "one of its axes missing";
  const seen = [...(u.axes === 0 ? [] : [`${program} draws it with ${axes}`]), ...(over.length === 0 ? [] : [`${u.axes === 0 ? `${program} lays` : "lays"} ${listed(over)} over the plot`])].join(", and ");
  const parts = listed(over.map((x) => x.replace("its axis titles", "its axes' titles").replace(/^its /u, "")));
  const said =
    by === "openpyxl"
      ? [...(u.axes === 0 ? [] : ["`delete = False` on its x_axis and its y_axis"]), ...(over.length === 0 ? [] : [`\`overlay = False\` on its ${parts}`])]
      : [...(u.axes === 0 ? [] : ['`<c:delete val="0"/>` in each axis']), ...(over.length === 0 ? [] : [`\`<c:overlay val="0"/>\` in its ${parts}`])];
  return { seen, fix: `${by === "openpyxl" ? "Set" : "Write"} ${said.join(" and ")}, which the file leaves unsaid` };
}
