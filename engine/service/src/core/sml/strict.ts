// Strict OOXML: the reader maps each Strict namespace to its transitional twin by this table, so one reader serves
// both classes. Relationship types map through core/opc's transitionalType. The table is ISO/IEC 29500-1's Strict
// namespaces for the parts a workbook holds. SimpleStrict.xlsx and sample.strict.xlsx, Strict workbooks of Apache
// POI's test files, use the first three.
const PAIRS: readonly (readonly [string, string])[] = [
  ["spreadsheetml/main", "spreadsheetml/2006/main"],
  ["officeDocument/relationships", "officeDocument/2006/relationships"],
  ["drawingml/main", "drawingml/2006/main"],
  ["drawingml/spreadsheetDrawing", "drawingml/2006/spreadsheetDrawing"],
  ["drawingml/chart", "drawingml/2006/chart"],
  ["drawingml/chartDrawing", "drawingml/2006/chartDrawing"],
  ["drawingml/picture", "drawingml/2006/picture"],
  ["officeDocument/sharedTypes", "officeDocument/2006/sharedTypes"],
  ["officeDocument/extendedProperties", "officeDocument/2006/extended-properties"],
  ["officeDocument/customProperties", "officeDocument/2006/custom-properties"],
  ["officeDocument/docPropsVTypes", "officeDocument/2006/docPropsVTypes"],
];
const STRICT_BASE = "http://purl.oclc.org/ooxml/";
const TRANSITIONAL_BASE = "http://schemas.openxmlformats.org/";
const TO_TRANSITIONAL: ReadonlyMap<string, string> = new Map(
  PAIRS.map(([strict, transitional]) => [STRICT_BASE + strict, TRANSITIONAL_BASE + transitional]),
);

export const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
export const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
export const STRICT_SML: string = `${STRICT_BASE}spreadsheetml/main`;

/** The transitional form of a namespace; any other namespace is returned as it is. */
export function transitionalNs(uri: string): string {
  return uri.startsWith(STRICT_BASE) ? (TO_TRANSITIONAL.get(uri) ?? uri) : uri;
}
