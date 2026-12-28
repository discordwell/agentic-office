// What a package is: its kind, from the content type of its main part, and its conformance class, from the type of the
// relationship that reaches that part.

export type PackageKind = "wordprocessing" | "spreadsheet" | "presentation";
export type Conformance = "transitional" | "strict";

/** Content types compare in lower case (RFC 9110 8.3.1 makes media types case-insensitive). */
const MAIN_TYPES: Readonly<Record<PackageKind, ReadonlySet<string>>> = {
  wordprocessing: new Set([
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    "application/vnd.ms-word.document.macroenabled.main+xml",
    "application/vnd.ms-word.template.macroenabledtemplate.main+xml",
  ]),
  spreadsheet: new Set([
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    "application/vnd.ms-excel.sheet.macroenabled.main+xml",
    "application/vnd.ms-excel.template.macroenabled.main+xml",
    "application/vnd.ms-excel.addin.macroenabled.main+xml",
  ]),
  presentation: new Set([
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
    "application/vnd.ms-powerpoint.presentation.macroenabled.main+xml",
    "application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml",
    "application/vnd.ms-powerpoint.template.macroenabled.main+xml",
  ]),
};
/** The main part of an .xlsb, which is a ZIP package of binary parts. */
export const BINARY_WORKBOOK_MAIN = "application/vnd.ms-excel.sheet.binary.macroenabled.main";

export function kindOfMain(contentType: string): PackageKind | null {
  for (const kind of ["wordprocessing", "spreadsheet", "presentation"] as const)
    if (MAIN_TYPES[kind].has(contentType)) return kind;
  return null;
}

/**
 * Kinds whose every XML part is tokenized at open. Word's core reads PackagePart.xml of any part and relies on open
 * to have refused a part that is not well formed; a workbook's reader asks partXml for the parts it touches.
 */
export const TOKENIZED_AT_OPEN: ReadonlySet<PackageKind> = new Set(["wordprocessing"]);
/** Kinds whose packages opened last are looked through for the same bytes, and a deck's for each part it shares. */
export const HELD_OPEN: ReadonlySet<PackageKind> = new Set(["wordprocessing", "presentation"]);

const TRANSITIONAL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
export const OFFICE_DOCUMENT: ReadonlySet<string> = new Set([
  `${TRANSITIONAL}officeDocument`,
  `${STRICT}officeDocument`,
]);

export function conformanceOf(officeDocumentType: string): Conformance {
  return officeDocumentType.startsWith(STRICT) ? "strict" : "transitional";
}

/**
 * Strict names that differ from their transitional twins beyond the namespace: extendedProperties is read in POI's
 * four Strict workbooks beside extended-properties in its transitional ones; customProperties is inferred from it.
 */
const STRICT_RENAMED: ReadonlyMap<string, string> = new Map([
  ["extendedProperties", "extended-properties"],
  ["customProperties", "custom-properties"],
]);

/** The transitional form of a relationship type, so that one table of types serves both classes. */
export function transitionalType(type: string): string {
  if (!type.startsWith(STRICT)) return type;
  const name = type.slice(STRICT.length);
  return TRANSITIONAL + (STRICT_RENAMED.get(name) ?? name);
}
