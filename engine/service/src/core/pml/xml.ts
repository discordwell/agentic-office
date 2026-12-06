// Reading PresentationML and DrawingML tokens: the namespaces a deck's parts use, and the element and attribute
// readers core/sml already has, which compare by namespace and never by prefix.
import type { PartName } from "@agentic-office/types";
import { elementRange } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Span } from "./model.ts";

export { attr, bool, descendants, int, isEl, kid, kids, nsAttr, relId } from "../sml/xml.ts";

export const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
export const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
export const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
export const A14 = "http://schemas.microsoft.com/office/drawing/2010/main";
export const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
export const CHART_EX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
export const DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
export const TABLE = "http://schemas.openxmlformats.org/drawingml/2006/table";
export const OLE = "http://schemas.openxmlformats.org/presentationml/2006/ole";
export const EXT_PROPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

/** The Span of element i of a part. */
export function spanOf(t: XmlTokens, part: PartName, i: number): Span {
  const r = elementRange(t, i);
  return { part, from: r.from, to: r.to, token: i };
}
