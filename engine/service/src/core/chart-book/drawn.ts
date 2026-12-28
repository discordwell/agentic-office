// What of a workbook a chart is drawn from: the workbook packed in the file with it, and its cells there.
import type { OpenDocument } from "@agentic-office/contracts";
import { parseA1, type Area, type PartName } from "@agentic-office/types";
import { partXml, relationshipsOf } from "../opc/index.ts";
import { decodeText } from "../xml/escape.ts";

/** A block of cells that a chart reads, on the sheet of this name in small letters. */
export interface Drawn {
  readonly sheet: string;
  readonly area: Area;
}

/** The workbook packed in the file behind a chart; null for one that is elsewhere, or none. */
export const chartBookOf = (doc: OpenDocument, chart: PartName): PartName | null => relationshipsOf(doc, chart).find((r) => r.part !== null && r.type.endsWith("/package"))?.part ?? null;

/** The cells that the chart is drawn from, and what of its references names none by its address, as a defined name does. */
export function areasDrawn(doc: OpenDocument, chart: PartName): { readonly areas: readonly Drawn[]; readonly unread: readonly string[] } {
  const x = partXml(doc, chart);
  const [areas, unread]: [Drawn[], string[]] = [[], []];
  for (const m of (x?.ok === true ? x.xml.text : "").matchAll(/<(?:\w+:)?f>([^<]*)</gu))
    // Cells apart from one another stand in brackets, with a comma between: (Sheet1!$A$2,Sheet1!$A$5).
    for (const ref of decodeText(m[1] ?? "").trim().replace(/^\(|\)$/gu, "").split(/,(?=(?:[^']*'[^']*')*[^']*$)/u)) {
      const [, quoted, plain, cells = ""] = /^(?:'((?:[^']|'')+)'|([^!'[\]]+))!(.+)$/u.exec(ref) ?? [];
      const range = parseA1(cells.replaceAll("$", ""));
      if (range.ok) areas.push({ sheet: (quoted?.replaceAll("''", "'") ?? plain ?? "").toLowerCase(), area: range.range });
      else if (ref !== "") unread.push(ref);
    }
  return { areas, unread };
}
