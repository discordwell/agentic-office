// A header or footer of more lines than the margin has room for: Excel prints it over the first or the last cells of the
// page, LibreOffice cuts it. A line for each of the two, with the margin that keeps it clear.
import { sheetsNow, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { partXml } from "@agentic-office/service/core/opc";
import { edgeTexts, type EdgeText } from "@agentic-office/service/core/printing";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Whether a page ends where somebody set it to, so that no page need be full. */
function hasBreaks({ doc }: BookRead, sheet: SheetModel): boolean {
  const x = sheet.part === null ? null : partXml(doc, sheet.part);
  return x?.ok !== true || x.xml.text.includes("<rowBreaks");
}

const onSheet = (read: BookRead, sheet: SheetModel): EdgeText[] =>
  sheet.kind !== "worksheet" || sheet.state !== "visible" ? [] : edgeTexts(read.model, sheet).filter((t) => t.which === "header" || !hasBreaks(read, sheet));

/** The headers and footers that run into the cells since the change; all of them where no old file is known. */
export function edgesOver({ was, now }: BookLook): Finding[] {
  const old = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  const all = now.model.sheets.flatMap((sheet) => {
    const before = old.get(sheet);
    const had = was === null || before === undefined ? [] : onSheet(was, before).map((t) => t.which);
    return onSheet(now, sheet).filter((t) => !had.includes(t.which)).map((text) => ({ sheet, text }));
  });
  return [...Map.groupBy(all, (a) => a.text.which)].flatMap(([which, on]): Finding[] => {
    const [first] = on;
    if (first === undefined) return [];
    const more = on.length - 1;
    const side = which === "header" ? "top" : "bottom";
    const margin = Math.max(...on.map((o) => o.text.margin));
    return [{
      key: `edge ${which} ${on.map((o) => o.sheet.name).join(" ")}`,
      // Programs lay a page's last rows each a little otherwise, its first alike.
      at: which === "header" ? cellsOn(first.sheet.name, first.text.over.map((c) => c.at)) : `sheet "${first.sheet.name}"`,
      seen: `${more === 0 ? "" : `and on ${more} more ${more === 1 ? "sheet" : "sheets"}: `}the page's ${which} of ${first.text.lines === 1 ? "1 line" : `${first.text.lines} lines`} needs more room than the ${side} margin leaves it: Excel prints it over ${which === "footer" ? "the page's last rows" : first.text.over.length === 1 ? "this cell" : "these cells"}, LibreOffice leaves a part of it out`,
      fix: `Set the ${side} margin to ${margin} inches (openpyxl: page_margins.${side} = ${margin})`,
      rank: 2,
    }];
  });
}
