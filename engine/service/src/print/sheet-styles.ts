// The workbook's Normal style stated in the copy that is drawn, where its file names no style: small writers leave the
// named styles out, and some the whole part. LibreOffice then draws each cell of a plain format in its own Liberation
// Sans 10 pt, whatever font the format states (measured with 24.2), where Excel draws that font, or Calibri 11 pt where
// the file has no styles.
import type { OpenDocument } from "@agentic-office/contracts";
import { stylesXml } from "../core/calc/package-parts.ts";
import { prefixed } from "../core/deck-refs/xml-edits.ts";
import { freeName, mainDocumentPart, packageParts, registryEdits, type PartEdit } from "../core/opc/index.ts";
import { childNamed, tokensOf } from "../core/refs/sheet-xml.ts";
import type { WorkbookModel } from "../core/sml/index.ts";
import { elementRange } from "../core/xml/access.ts";
import { spliceXml, type XmlSplice } from "../core/xml/patch.ts";

const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";

function stylesMade(doc: OpenDocument, model: WorkbookModel): PartEdit[] {
  const name = freeName(doc, "/xl/", "styles");
  const { edits } = registryEdits(doc, [{ source: mainDocumentPart(doc), fresh: [{ name, rel: REL, type: TYPE }] }]);
  return [{ part: name, text: stylesXml(model) }, ...edits];
}

/** The styles part with its Normal style, or nothing where the file names its styles. */
export function normalEdits(doc: OpenDocument, model: WorkbookModel): PartEdit[] {
  const part = packageParts(doc).find((p) => p.contentType === TYPE)?.name;
  if (part === undefined) return stylesMade(doc, model);
  const t = tokensOf(doc, part);
  const formats = childNamed(t, t.root, "cellXfs");
  if (formats === undefined) return [];
  const [list, xf, styles, style] = ["cellStyleXfs", "xf", "cellStyles", "cellStyle"].map((n) => prefixed(t, formats, n));
  const { from, to } = elementRange(t, formats);
  const splices: XmlSplice[] = [];
  if (childNamed(t, t.root, "cellStyleXfs") === undefined)
    splices.push({ from, to: from, text: `<${list} count="1"><${xf} numFmtId="0" fontId="0" fillId="0" borderId="0"/></${list}>` });
  if (childNamed(t, t.root, "cellStyles") === undefined)
    splices.push({ from: to, to, text: `<${styles} count="1"><${style} name="Normal" xfId="0" builtinId="0"/></${styles}>` });
  return splices.length === 0 ? [] : [{ part, text: spliceXml(t.source, splices) }];
}
