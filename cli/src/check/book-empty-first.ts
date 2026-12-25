// A sheet with nothing in it that a new workbook opens on: openpyxl makes one with every workbook, "Sheet", and a script
// that puts its own sheets beside it leaves it there, so that whoever opens the file sees an empty grid.
import type { Finding } from "@agentic-office/service/ao/check";
import { partXml } from "@agentic-office/service/core/opc";
import type { SheetModel } from "@agentic-office/service/core/sml";
import type { BookLook } from "./parts.ts";

/** The names that programs give a sheet nobody named, a number behind them or none. */
const UNNAMED = /^(?:sheet|worksheet|tabelle|blatt|feuil|feuille|hoja|foglio|planilha|folha|ark|regneark|blad|arkusz|лист)\s?\d*$/iu;
/** What a sheet without a cell may show: a picture, a form's fields. */
const DRAWS = /<(?:\w+:)?(?:drawing|legacyDrawing|picture|oleObjects|controls)\b/u;

type Read = BookLook["now"];
function isEmpty({ doc }: Read, s: SheetModel): boolean {
  if (s.kind !== "worksheet" || s.part === null || s.cells.count > 0 || s.charts.length + s.notes.length + s.tables.length > 0) return false;
  const read = partXml(doc, s.part);
  return read?.ok === true && !DRAWS.test(read.xml.text);
}

export function emptyFirst({ was, now }: BookLook): Finding[] {
  const sheet = now.model.sheets.find((s) => s.key === now.model.opens);
  if (sheet === undefined || !UNNAMED.test(sheet.name) || was?.model.sheets.some((s) => s.name === sheet.name) === true) return [];
  if (!isEmpty(now, sheet) || now.model.sheets.every((s) => s === sheet || s.state !== "visible" || isEmpty(now, s))) return [];
  return [{
    key: "empty first sheet",
    at: `sheet "${sheet.name}"`,
    seen: "holds nothing, and the workbook opens on it",
    fix: `Take it out (openpyxl, which makes it with every new workbook: \`wb.remove(wb["${sheet.name}"])\`)`,
    rank: 1,
  }];
}
