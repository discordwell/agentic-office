// The namespaces a deck's parts use (ECMA-376 Part 1, and Microsoft's p14 extensions), and the element helpers
// the workbook reader already holds, which read any OOXML part.
export {
  at,
  bool,
  canon,
  descendants,
  kid,
  kids,
  num,
  rid,
  shape,
  textOf,
  type XElement,
} from "../../xlsx/reader/xml.ts";

export const NS = {
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
  a14: "http://schemas.microsoft.com/office/drawing/2010/main",
  ext: "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
  vt: "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
} as const;

/** The Strict PresentationML namespace (ECMA-376 Part 1, Annex A). */
export const STRICT_P = "http://purl.oclc.org/ooxml/presentationml/main";

/** p14:sectionLst's extension (MS-PPTX 2.3.18). */
export const SECTIONS_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";

/** An xsd:int attribute in EMU or 60,000ths of a degree; undefined when absent or not a number. */
export function int(v: string | undefined): number | undefined {
  if (v === undefined || v.trim() === "") return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

/** An xsd:boolean attribute; undefined when absent. */
export function flag(v: string | undefined): boolean | undefined {
  return v === undefined ? undefined : v === "1" || v === "true";
}
