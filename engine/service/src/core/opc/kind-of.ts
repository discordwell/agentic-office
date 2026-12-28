// A package's kind told from its list of content types alone, before it is opened as one.
import { workMeter } from "../xml/meter.ts";
import { CONTENT_TYPES_PART, parseContentTypes } from "./content-types.ts";
import { BINARY_WORKBOOK_MAIN, kindOfMain, type PackageKind } from "./kind.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import { decodeEntry } from "./package.ts";
import { partKey } from "./part-name.ts";
import { decodePart } from "./xml-part.ts";
import { readZip } from "./zip-read.ts";

/** The kind of the package these bytes are, a binary workbook's too; null for bytes that are none of the three. */
export function kindOfBytes(bytes: Uint8Array): PackageKind | null {
  const meter = workMeter();
  const zip = readZip(bytes, DEFAULT_LIMITS, meter);
  if (!zip.ok) return null;
  const entries = zip.archive.entries;
  const list = entries.find((e) => partKey(e.name) === partKey(CONTENT_TYPES_PART));
  const read = list === undefined ? null : decodeEntry(list, CONTENT_TYPES_PART, DEFAULT_LIMITS, meter, decodePart);
  const types = read?.ok === true ? parseContentTypes(read.xml.tokens) : null;
  if (types?.ok !== true) return null;
  const parts = new Set(entries.map((e) => partKey(e.name)));
  for (const [part, type] of [...types.types.named].filter(([part]) => parts.has(part)).concat([...types.types.defaults])) {
    const kind = type.toLowerCase() === BINARY_WORKBOOK_MAIN ? "spreadsheet" : kindOfMain(type.toLowerCase());
    if (kind !== null) return kind;
  }
  return null;
}
