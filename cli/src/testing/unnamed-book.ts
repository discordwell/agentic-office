// Workbooks as small writers leave them: with no named style, no base formats, or no styles part at all, each beside
// the one that names its Normal style. Test code only.
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
  withoutParts,
} from "@agentic-office/service/core/opc";
import { withPart } from "./book-part.ts";

const STYLES = "xl/styles.xml";
const NAMED = '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>';
const BASES = '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>';

/** Three short columns of the default format, Calibri 11 pt. */
export function namedBook(): Uint8Array {
  const s = new XSheet("Dowels");
  s.line(1, 1, [{ v: "cotters" }, { v: "spindles" }, { v: "by the saw" }]);
  s.line(2, 1, [{ v: 41 }, { v: 57 }, { v: 63 }]);
  return writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false });
}

export const unnamedBook = (): Uint8Array => withPart(namedBook(), STYLES, NAMED, "");
export const baselessBook = (): Uint8Array => withPart(unnamedBook(), STYLES, BASES, "");

/** The book with no styles part, nor a word of it in its relationships and content types. */
export function stylelessBook(): Uint8Array {
  const opened = openPackage(namedBook(), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const { doc } = opened;
  const edits = packageParts(doc).flatMap(({ name }) => {
    const read = /\/(?:workbook\.xml\.rels|\[Content_Types\]\.xml)$/u.test(name) ? partXml(doc, name) : undefined;
    return read?.ok !== true
      ? []
      : [{ part: name, text: read.xml.text.replace(/<(?:Override|Relationship)\b[^>]*styles\.xml[^>]*>/u, "") }];
  });
  const cut = replaceParts(doc, edits);
  const made = cut.ok ? withoutParts(cut.doc, [`/${STYLES}`]) : cut;
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}
