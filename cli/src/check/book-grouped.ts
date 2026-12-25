// Sheets that a change left selected together: Excel opens them as a group, "[Group]" behind the file's name, and what is
// typed into the one in sight goes into the same cells of the others. A script that names another sheet as the one to
// open on leaves the old one selected beside it, as openpyxl does: the one it opens on is selected whether or not its
// own view says so.
import type { Finding } from "@agentic-office/service/ao/check";
import { partXml } from "@agentic-office/service/core/opc";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Sheets named one by one. */
const NAMED = 4;
const SELECTED = /<(?:\w+:)?sheetView\s[^>]*\btabSelected="(?:1|true)"/u;

type Read = NonNullable<BookLook["was"]>;
function selectedIn({ doc, model }: Read): SheetModel[] {
  const said = model.sheets.filter((s) => {
    const read = s.state !== "visible" || s.part === null ? undefined : partXml(doc, s.part);
    return read?.ok === true && SELECTED.test(read.xml.text);
  });
  return model.sheets.filter((s) => said.includes(s) || (s.key === model.opens && s.state === "visible"));
}

export function groupedSheets({ was, now }: BookLook): Finding[] {
  const sheets = selectedIn(now);
  if (sheets.length < 2 || (was !== null && selectedIn(was).length > 1)) return [];
  const shown = sheets.find((s) => s.key === now.model.opens) ?? sheets[0];
  const others = sheets.filter((s) => s !== shown);
  const quoted = (all: readonly SheetModel[]): string => listed([...all.slice(0, NAMED).map((s) => `"${s.name}"`), ...(all.length > NAMED ? [`${all.length - NAMED} more`] : [])]);
  return [{
    key: "grouped sheets",
    at: `sheets ${quoted(sheets)}`,
    seen: `are selected together, so that Excel opens them as a group and what is typed into one goes into the same cells of ${sheets.length === 2 ? "the other" : "the others"}`,
    fix: `Leave "${shown?.name ?? ""}" alone selected (openpyxl: sheet.sheet_view.tabSelected = False for ${quoted(others)})`,
    rank: 1,
  }];
}
