// What kind of kept part a relationship reaches, by the last segment of its transitional type, which Microsoft's
// own types (threadedComment, slicer, timeline, rdRichValue,...) share with ECMA-376's.
import type { KeptKind } from "@agentic-office/contracts";

const BY_TYPE: ReadonlyMap<string, KeptKind> = new Map([
  ["drawing", "drawing"],
  ["chartUserShapes", "drawing"],
  ["chart", "chart"],
  ["chartEx", "chart"],
  ["image", "image"],
  ["hdphoto", "image"],
  ["video", "image"],
  ["audio", "image"],
  ["media", "image"],
  ["vmlDrawing", "vml"],
  ["comments", "comments"],
  ["threadedComment", "threaded_comments"],
  ["pivotTable", "pivot_table"],
  ["pivotCacheDefinition", "pivot_cache"],
  ["pivotCacheRecords", "pivot_cache"],
  ["slicer", "slicer"],
  ["slicerCache", "slicer"],
  ["timeline", "timeline"],
  ["timelineCache", "timeline"],
  ["queryTable", "query_table"],
  ["connections", "connections"],
  ["externalLink", "external_link"],
  ["vbaProject", "vba"],
  ["vbaProjectSignature", "vba"],
  ["vbaProjectSignatureAgile", "vba"],
  ["vbaProjectSignatureV3", "vba"],
  ["ctrlProp", "control"],
  ["control", "control"],
  ["activeXControlBinary", "control"],
  ["oleObject", "ole"],
  ["package", "ole"],
  ["customXml", "custom_xml"],
  ["customXmlProps", "custom_xml"],
  ["xmlMaps", "custom_xml"],
  ["printerSettings", "printer_settings"],
  ["calcChain", "calc_chain"],
  ["sheetMetadata", "cell_metadata"],
  ["theme", "theme"],
  ["themeOverride", "theme"],
  ["core-properties", "doc_props"],
  ["extended-properties", "doc_props"],
  ["custom-properties", "doc_props"],
  ["thumbnail", "doc_props"],
  ["origin", "doc_props"],
  ["signature", "doc_props"],
]);

/** Types of the "other" kind that hold no cell reference. Any other unknown type is scanned as opaque. */
const PLAIN_OTHER: ReadonlySet<string> = new Set([
  "person",
  "chartStyle",
  "chartColorStyle",
  "webextension",
  "webextensiontaskpanes",
  "revisionHeaders",
  "revisionLog",
  "usernames",
  "volatileDependencies",
  "classificationlabels",
  "customData",
  "customDataProps",
  "featurePropertyBag",
  "namedSheetView",
  "documenttasks",
  "customStorage",
]);

export function lastSegment(type: string): string {
  return type.slice(type.lastIndexOf("/") + 1);
}

export function keptKindOf(type: string | null): KeptKind {
  if (type === null) return "other";
  const name = lastSegment(type);
  if (
    name.startsWith("rdRichValue") ||
    name.startsWith("rdArray") ||
    name.startsWith("rdSupporting") ||
    name === "richStyles" ||
    name === "richValueRel"
  )
    return "rich_value";
  return BY_TYPE.get(name) ?? "other";
}

/** An "other" part whose type is known to hold no reference to a cell. */
export function isPlainOther(type: string | null): boolean {
  return type === null || PLAIN_OTHER.has(lastSegment(type));
}
