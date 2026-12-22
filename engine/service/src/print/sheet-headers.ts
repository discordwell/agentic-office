// The line ends of a printed header or footer in the copy that is drawn: Excel writes one as _x000D_ and openpyxl as
// _x000a_, which Excel reads as a new line and LibreOffice prints as those letters.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartEdit } from "../core/opc/index.ts";
import { childNamed, textOf, tokensOf } from "../core/refs/sheet-xml.ts";
import { decodedLines } from "../core/sml/strings.ts";
import type { WorkbookModel } from "../core/sml/index.ts";
import { childElements, escapeText, spliceXml } from "../core/xml/index.ts";

/** The parts of the sheets whose headers or footers hold such a line end, each written as the new line it is. */
export function headerEdits(doc: OpenDocument, model: WorkbookModel): PartEdit[] {
  return model.sheets.flatMap(({ part, kind }): PartEdit[] => {
    if (part === null || kind !== "worksheet") return [];
    const t = tokensOf(doc, part);
    const el = childNamed(t, t.root, "headerFooter");
    const splices = (el === undefined ? [] : childElements(t, el)).flatMap((k) => {
      const held = textOf(t, k);
      const drawn = decodedLines(held?.text ?? "");
      return held === null || drawn === held.text ? [] : [{ from: held.from, to: held.to, text: escapeText(drawn) }];
    });
    return splices.length === 0 ? [] : [{ part, text: spliceXml(t.source, splices) }];
  });
}
