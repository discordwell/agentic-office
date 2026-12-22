// The package: the part registry over the container, openPackage under the safe-unzip limits, and savePackage.
// replaceParts is in replace.ts. A document is a value: an edit returns a new one that shares every untouched
// entry with the old, and only edited parts are written again.
import type {
  OpenDocument,
  OpenLimits,
  OpenResult,
  PackageRefusal,
} from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { workMeter, type WorkMeter } from "../xml/meter.ts";
import {
  CONTENT_TYPES_PART,
  contentTypeOf,
  parseContentTypes,
  type ContentTypes,
} from "./content-types.ts";
import { entryBytes, type EntryBytes } from "./inflate.ts";
import {
  BINARY_WORKBOOK_MAIN,
  conformanceOf,
  kindOfMain,
  OFFICE_DOCUMENT,
  TOKENIZED_AT_OPEN,
  type Conformance,
  type PackageKind,
} from "./kind.ts";
import { holdsEncryptionInfo, holdsStream, isCompoundFile, PRESENTATION_STREAMS } from "./ole2.ts";
import { itemNameOf, partKey, partNameOf, relationshipsSource } from "./part-name.ts";
import { parseRelationships, type Relationship } from "./relationships.ts";
import {
  decodePart,
  readPart,
  type LazyRead,
  type LazyXml,
  type XmlPart,
  type XmlRead,
} from "./xml-part.ts";
import { readZip, type ZipEntry } from "./zip-read.ts";
import { writeZip, type WriteEntry } from "./zip-write.ts";

export interface PackagePart {
  readonly name: PartName;
  readonly contentType: string | null;
  /**
   * The text and tokens of an XML part; null for any other part. In a workbook only the main part and the
   * relationships are tokenized at open, and reading the tokens of another part tokenizes it (see partXml).
   */
  readonly xml: XmlPart | null;
}
export type { XmlPart };
/** New content for a part. A part the package lacks is added; its content type is the caller's edit. */
export type PartEdit =
  | { readonly part: PartName; readonly text: string }
  | { readonly part: PartName; readonly bytes: Uint8Array };
export type PackageResult =
  | { readonly ok: true; readonly doc: OpenDocument }
  | { readonly ok: false; readonly refusal: PackageRefusal };

export interface Part extends PackagePart {
  readonly xml: LazyXml | null;
}
export interface Slot {
  readonly part: Part;
  /** The archive entry it was read from, or null for a part added since. */
  readonly entry: ZipEntry | null;
  /** The part's new bytes, uncompressed, once it was edited. */
  readonly data: Uint8Array | null;
}
export interface Container {
  readonly comment: Uint8Array;
  readonly trailing: Uint8Array;
  readonly limits: OpenLimits;
}
export interface PackageModel extends Container {
  readonly slots: readonly Slot[];
  readonly index: ReadonlyMap<string, number>;
  readonly types: ContentTypes;
  /** By the key of their source part, "" for the package's own. */
  readonly relationships: ReadonlyMap<string, readonly Relationship[]>;
  readonly main: PartName;
  readonly kind: PackageKind;
  readonly conformance: Conformance;
}

/** What every caller that names no kind opens: a Word file. */
const WORD_ONLY: readonly PackageKind[] = ["wordprocessing"];

export function model(doc: OpenDocument): PackageModel {
  return doc as unknown as PackageModel;
}

/** An empty folder entry: kept for the save, never a part. */
export function isFolder(s: Slot): boolean {
  return s.entry?.folder === true;
}

export function refuse(
  reason: PackageRefusal["reason"],
  detail: string,
): { readonly ok: false; readonly refusal: PackageRefusal } {
  return { ok: false, refusal: { reason, detail } };
}

/**
 * The XML the core reads: OPC and Office types (application/vnd.*+xml), application/xml and text/xml, or by
 * extension when the package gives the part no type. Other XML, such as an SVG picture, is opaque media, so a
 * document type declaration in an exported image does not refuse the document.
 */
export function isXmlPart(name: PartName, contentType: string | null): boolean {
  if (contentType === null) return /\.(?:xml|rels)$/i.test(name);
  const type = contentType.toLowerCase();
  return (
    type === "application/xml" ||
    type === "text/xml" ||
    (type.startsWith("application/vnd.") && type.endsWith("+xml"))
  );
}

export function decodeEntry(
  entry: ZipEntry,
  name: PartName,
  limits: OpenLimits,
  meter: WorkMeter,
  read: typeof decodePart,
): LazyRead {
  const bytes = entryBytes(entry, limits, meter);
  return bytes.ok ? read(name, bytes.bytes, meter) : bytes;
}

/** An OLE2 file is no package: name what it is when that tells the caller more than a damaged archive would. */
function compoundRefusal(
  bytes: Uint8Array,
  accept: readonly PackageKind[],
  meter: WorkMeter,
): PackageRefusal | null {
  if (!isCompoundFile(bytes)) return null;
  if (holdsEncryptionInfo(bytes, meter))
    return { reason: "encrypted", detail: "an OLE2 container with an EncryptionInfo stream" };
  const binaryKinds = accept.includes("presentation") || accept.includes("spreadsheet");
  if (binaryKinds && holdsStream(bytes, PRESENTATION_STREAMS, meter))
    return { reason: "binary_presentation", detail: "an OLE2 file with a deck's stream (.ppt)" };
  if (accept.includes("spreadsheet"))
    return {
      reason: "binary_workbook",
      detail: "an OLE2 file with no EncryptionInfo stream (.xls)",
    };
  return null;
}

/**
 * Opens a package under the limits, if its main part is of a kind in accept. Every entry is inflated once and
 * checked against its CRC, every XML part is decoded and its prolog scanned, and the parts that open must read
 * are tokenized: the content types, the relationships, the main part, and for Word every XML part.
 */
export function openPackage(
  bytes: Uint8Array,
  limits: OpenLimits,
  accept: readonly PackageKind[] = WORD_ONLY,
  meter: WorkMeter = workMeter(),
): OpenResult {
  const compound = compoundRefusal(bytes, accept, meter);
  if (compound !== null) return { ok: false, refusal: compound };
  // The document keeps views into these bytes, so it owns a copy and stays a value whatever the caller does next.
  const zip = readZip(new Uint8Array(bytes), limits, meter);
  meter.units += bytes.length;
  if (!zip.ok) return zip;
  const entries = zip.archive.entries;
  const typesAt = entries.findIndex((e) => partKey(e.name) === partKey(CONTENT_TYPES_PART));
  const typesEntry = entries[typesAt];
  if (typesEntry === undefined)
    return refuse("missing_part", "the package has no [Content_Types].xml");
  const typesXml = decodeEntry(typesEntry, CONTENT_TYPES_PART, limits, meter, readPart);
  if (!typesXml.ok) return typesXml;
  const types = parseContentTypes(typesXml.xml.tokens);
  if (!types.ok) return refuse("xml_malformed", `${CONTENT_TYPES_PART}: ${types.detail}`);
  const slots: Slot[] = [];
  for (const [k, entry] of entries.entries()) {
    const name = partNameOf(entry.name);
    const contentType = k === typesAt || entry.folder ? null : contentTypeOf(types.types, name);
    let xml: LazyXml | null = k === typesAt ? typesXml.xml : null;
    if (k !== typesAt && !entry.folder && isXmlPart(name, contentType)) {
      const r = decodeEntry(entry, name, limits, meter, decodePart);
      if (!r.ok) return r;
      xml = r.xml;
    } else if (k !== typesAt) {
      const r = entryBytes(entry, limits, meter);
      if (!r.ok) return r;
    }
    slots.push({ part: { name, contentType, xml }, entry, data: null });
  }
  const { comment, trailing } = zip.archive;
  return assemble(slots, types.types, { comment, trailing, limits }, accept, meter);
}

function tokenized(s: Slot, meter: WorkMeter): XmlRead {
  return s.part.xml === null
    ? refuse("missing_part", `${s.part.name} has no XML`)
    : s.part.xml.tokenize(meter);
}

function readRelationships(
  slots: readonly Slot[],
  meter: WorkMeter,
): ReadonlyMap<string, readonly Relationship[]> | PackageRefusal {
  const relationships = new Map<string, readonly Relationship[]>();
  for (const s of slots) {
    const source = relationshipsSource(s.part.name);
    if (source === undefined || s.part.xml === null) continue;
    const t = tokenized(s, meter);
    if (!t.ok) return t.refusal;
    const r = parseRelationships(t.xml.tokens, source);
    if (!r.ok) return { reason: "xml_malformed", detail: `${s.part.name}: ${r.detail}` };
    relationships.set(source === null ? "" : partKey(source), r.relationships);
  }
  return relationships;
}

/** A deck's slots, each XML part read under Office's prefixes whatever program wrote it; its own bytes stay beside. */
const inOfficeNames = (slots: readonly Slot[], meter: WorkMeter): readonly Slot[] =>
  slots.map((s) => {
    const xml = s.part.xml?.inOfficeNames(meter) ?? null;
    return xml === s.part.xml ? s : { ...s, part: { ...s.part, xml } };
  });

export function assemble(
  given: readonly Slot[],
  types: ContentTypes,
  container: Container,
  accept: readonly PackageKind[],
  meter: WorkMeter,
): PackageResult {
  const index = new Map<string, number>();
  for (const [k, s] of given.entries()) if (!isFolder(s)) index.set(partKey(s.part.name), k);
  const relationships = readRelationships(given, meter);
  if ("reason" in relationships) return { ok: false, refusal: relationships };
  const own = relationships.get("");
  if (own === undefined) return refuse("missing_part", "the package has no /_rels/.rels");
  const office = own.find((r) => OFFICE_DOCUMENT.has(r.type));
  if (office === undefined)
    return refuse("unsupported_main_part", "the package has no officeDocument relationship");
  if (office.part === null)
    return refuse(
      "unsupported_main_part",
      `the main document is outside the package: ${office.target}`,
    );
  const at = index.get(partKey(office.part));
  const main = at === undefined ? undefined : given[at];
  if (main === undefined)
    return refuse("missing_part", `the main document ${office.part} is not in the package`);
  const type = main.part.contentType?.toLowerCase() ?? "none";
  const kind = kindOfMain(type);
  if (type === BINARY_WORKBOOK_MAIN && accept.includes("spreadsheet"))
    return refuse("binary_workbook", `the main document ${main.part.name} is binary (.xlsb)`);
  if (kind === null || !accept.includes(kind))
    return refuse(
      "unsupported_main_part",
      `the main document ${main.part.name} has content type ${type}`,
    );
  const conformance = conformanceOf(office.type);
  if (kind === "presentation" && conformance === "strict")
    return refuse("strict_presentation", `the deck ${main.part.name} is Strict`);
  const read = tokenized(main, meter);
  if (!read.ok) return read;
  const slots = kind === "presentation" ? inOfficeNames(given, meter) : given;
  if (TOKENIZED_AT_OPEN.has(kind))
    for (const s of slots) {
      const r = s.part.xml === null ? null : s.part.xml.tokenize(meter);
      if (r?.ok === false) return r;
    }
  const m: PackageModel = {
    ...container,
    slots,
    index,
    types,
    relationships,
    main: main.part.name,
    kind,
    conformance,
  };
  return { ok: true, doc: m as unknown as OpenDocument };
}

/** Writes the package. An entry that was not edited is copied as the raw bytes it was read as. */
export function savePackage(doc: OpenDocument, meter?: WorkMeter): Uint8Array {
  const m = model(doc);
  const entries = m.slots.map((s): WriteEntry =>
    s.data === null && s.entry !== null
      ? { kind: "copy", entry: s.entry }
      : {
          kind: "data",
          name: itemNameOf(s.part.name),
          data: s.data ?? new Uint8Array(0),
          like: s.entry,
        },
  );
  return writeZip(entries, m.comment, m.trailing, meter);
}

/** The parts in archive order. */
export function packageParts(doc: OpenDocument): readonly PackagePart[] {
  return model(doc)
    .slots.filter((s) => !isFolder(s))
    .map((s) => s.part);
}

function slotOf(doc: OpenDocument, name: string): Slot | undefined {
  const m = model(doc);
  const at = m.index.get(partKey(name));
  return at === undefined ? undefined : m.slots[at];
}

/** The part with this name, compared as part names compare. */
export function packagePart(doc: OpenDocument, name: string): PackagePart | undefined {
  return slotOf(doc, name)?.part;
}

/**
 * An XML part's text and tokens, tokenizing it on first use and charging meter for that; later calls cost nothing.
 * A part that is not well formed is refused here, not at open. Undefined when the package has no such XML part.
 */
export function partXml(doc: OpenDocument, name: string, meter?: WorkMeter): XmlRead | undefined {
  const xml = slotOf(doc, name)?.part.xml;
  return xml === null || xml === undefined ? undefined : xml.tokenize(meter ?? workMeter());
}

const sameBytes = (x: Uint8Array, y: Uint8Array): boolean => {
  if (x.length !== y.length) return false;
  for (let k = 0; k < x.length; k++) if (x[k] !== y[k]) return false;
  return true;
};

/**
 * Whether the part holds the same bytes, uncompressed, in both documents: false when either lacks it or cannot be
 * read. A part neither edited shares its slot or its archive entry, and an entry copied into a saved package keeps its
 * compressed bytes, which inflate the same: those compare without inflating, as a write's checks compare every part.
 */
export function samePart(a: OpenDocument, b: OpenDocument, name: string): boolean {
  const [x, y] = [slotOf(a, name), slotOf(b, name)];
  if (x === undefined || y === undefined) return false;
  if (x === y || (x.data !== null && x.data === y.data)) return true;
  const [ex, ey] = [x.entry, y.entry];
  if (x.data === null && y.data === null && ex !== null && ey !== null) {
    if (ex === ey) return true;
    const packed = (e: ZipEntry): Uint8Array =>
      e.record.subarray(e.dataStart, e.dataStart + e.compressedSize);
    if (ex.method === ey.method && ex.size === ey.size && sameBytes(packed(ex), packed(ey)))
      return true;
  }
  const [bx, by] = [partBytes(a, name), partBytes(b, name)];
  return bx !== undefined && by !== undefined && bx.ok && by.ok && sameBytes(bx.bytes, by.bytes);
}

/** What tells a part's bytes from another's without unpacking them, their checksum and length; null for one edited since. */
export function partStamp(doc: OpenDocument, name: string): string | null {
  const s = slotOf(doc, name);
  return s === undefined || s.data !== null || s.entry === null ? null : `${s.entry.crc}:${s.entry.size}`;
}

/** A part's bytes, uncompressed. */
export function partBytes(doc: OpenDocument, name: string): EntryBytes | undefined {
  const s = slotOf(doc, name);
  if (s === undefined) return undefined;
  if (s.data !== null) return { ok: true, bytes: s.data };
  return s.entry === null ? undefined : entryBytes(s.entry, model(doc).limits, workMeter());
}

/** The relationships whose source is this part, or the package's own when source is null. */
export function relationshipsOf(
  doc: OpenDocument,
  source: PartName | null,
): readonly Relationship[] {
  return model(doc).relationships.get(source === null ? "" : partKey(source)) ?? [];
}

export function mainDocumentPart(doc: OpenDocument): PartName {
  return model(doc).main;
}

export function packageKind(doc: OpenDocument): PackageKind {
  return model(doc).kind;
}

/** Strict when Strict's officeDocument relationship reaches the main part. */
export function packageConformance(doc: OpenDocument): Conformance {
  return model(doc).conformance;
}

/** The parts that savePackage writes anew rather than copying their raw entries. */
export function changedParts(doc: OpenDocument): readonly PartName[] {
  return model(doc)
    .slots.filter((s) => s.data !== null)
    .map((s) => s.part.name);
}
