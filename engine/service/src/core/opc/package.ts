// The package: the part registry over the container, openPackage under the safe-unzip limits, and savePackage.
// replaceParts is in replace.ts. A document is a value: an edit returns a new one that shares every untouched
// entry with the old, and only edited parts are written again.
import type {
  OpenDocument,
  OpenLimits,
  OpenResult,
  PackageRefusal,
} from "@agentic-office/contracts";
import { emptiedToo } from "@agentic-office/contracts/marks";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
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
import { samePacked } from "./packed.ts";
import { isInPieces } from "./pieces.ts";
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
  /** The part's new bytes, uncompressed, once it was edited, and those that it had when it was packed last. */
  readonly data: Uint8Array | null;
  readonly before?: Uint8Array | null;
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

/** A part read before from the bytes an entry holds, which opening takes as it was read; null to read the entry. */
export type ReadBefore = (entry: ZipEntry, contentType: string | null) => Part | null;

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

/** How many of the packages opened last are looked through: the files a caller goes between, each as it was and as written. */
const LAST = 16;
/** Those packages, each read whole as it opened, for as long as something else holds them, and the bytes each owns. */
let last: readonly WeakRef<OpenDocument>[] = [];
emptiedToo(() => (last = []));
const OWNED = new WeakMap<OpenDocument, Uint8Array>();
/** The bytes nobody writes into any more, which a package opened from them keeps as they are. */
const STILL = new WeakSet<Uint8Array>();
/** What a package opened from a write of ours was written as: saved again, it is those bytes. */
const WRITTEN = new WeakMap<OpenDocument, Uint8Array>();

const sameLimits = (a: OpenLimits, b: OpenLimits): boolean =>
  a.maxEntries === b.maxEntries && a.maxPartBytes === b.maxPartBytes && a.maxTotalBytes === b.maxTotalBytes && a.maxRatio === b.maxRatio;

const isSame = (own: Uint8Array, bytes: Uint8Array): boolean =>
  own === bytes || (own.length === bytes.length && Buffer.compare(own, bytes) === 0);

/** These bytes for whoever keeps them, and writes nothing into them: those one of the packages opened last has, or a copy. */
export function keptBytes(bytes: Uint8Array): Uint8Array {
  const owned = last.map((r) => r.deref()).map((doc) => (doc === undefined ? undefined : OWNED.get(doc)));
  const kept = owned.find((own) => own !== undefined && isSame(own, bytes)) ?? new Uint8Array(bytes);
  STILL.add(kept);
  return kept;
}

/** The package these very bytes opened as under these limits, where it is one of the last and of a kind in accept. */
export function openedBefore(bytes: Uint8Array, limits: OpenLimits, accept: readonly PackageKind[]): OpenDocument | undefined {
  const held = last.flatMap((r) => r.deref() ?? []);
  const had = held.find((doc) => {
    const [own, m] = [OWNED.get(doc), model(doc)];
    return own !== undefined && accept.includes(m.kind) && sameLimits(m.limits, limits) && isSame(own, bytes);
  });
  if (had !== undefined) last = [had, ...held.filter((doc) => doc !== had)].map((doc) => new WeakRef(doc));
  return had;
}

/** An XML part of fewer bytes is tokenized whole as quickly as in part. */
const LONG = 1 << 16;

/** Whether two texts are alike in most of their length, as two versions of one document's are: seen in samples of the one. */
function isLike(was: string, now: string): boolean {
  const samples = 6;
  let found = 0;
  for (let k = 0; k < samples; k++) {
    const at = Math.floor(((k + 0.5) * now.length) / samples);
    if (was.includes(now.slice(at, at + 200))) found++;
  }
  return found * 2 >= samples;
}

/**
 * The parts of a Word file as they were read in one of the packages opened last: the very part where it says the same,
 * and a long one tokenized only where the two differ, where it is another version of it.
 */
function likeBefore(limits: OpenLimits): ReadBefore {
  let held: PackageModel[] | null = null;
  return (entry, contentType) => {
    const name = partNameOf(entry.name);
    if (!isXmlPart(name, contentType)) return null;
    held ??= last.flatMap((r) => r.deref() ?? []).map(model).filter((m) => TOKENIZED_AT_OPEN.has(m.kind) && sameLimits(m.limits, limits));
    const there = held.flatMap((m) => {
      const s = m.slots[m.index.get(partKey(name)) ?? -1];
      return s !== undefined && s.part.xml !== null && s.part.contentType === contentType ? [{ ...s, xml: s.part.xml }] : [];
    });
    const same = there.filter((s) => s.data === null && s.entry?.crc === entry.crc && s.entry.size === entry.size);
    const packed = same.find((s) => s.entry !== null && samePacked(s.entry, entry));
    if (packed !== undefined) return packed.part;
    if (same.length === 0 && (entry.size < LONG || there.length === 0)) return null;
    const read = decodeEntry(entry, name, limits, workMeter(), decodePart);
    if (!read.ok) return null;
    const { text, encoding } = read.xml;
    const encoded = there.filter(({ xml }) => xml.encoding.form === encoding.form && xml.encoding.bom === encoding.bom);
    const said = encoded.find(({ xml }) => xml.text === text);
    if (said !== undefined) return said.part;
    for (const { xml: was } of entry.size < LONG ? [] : encoded) {
      const xml = isLike(was.text, text) ? was.withText(text, workMeter()) : null;
      if (xml !== null) return { name, contentType, xml };
    }
    return null;
  };
}

/**
 * A deck's part as one of the decks opened last holds it, packed in the same bytes: a file made of another shares every
 * part its edits did not touch, and what was read from them (read-once.ts).
 */
function partOfLast(limits: OpenLimits): ReadBefore {
  const decks = last.flatMap((r) => r.deref() ?? []).map(model).filter((m) => m.kind === "presentation" && sameLimits(m.limits, limits)).slice(0, 3);
  return (entry, contentType) => {
    for (const m of decks) {
      const at = m.index.get(partKey(partNameOf(entry.name)));
      const s = at === undefined ? undefined : m.slots[at];
      if (s?.entry != null && s.data === null && s.part.contentType === contentType && samePacked(s.entry, entry)) return s.part;
    }
    return null;
  };
}

/**
 * Opens a package under the limits, if its main part is of a kind in accept. Every entry is inflated once and
 * checked against its CRC, every XML part is decoded and its prolog scanned, and the parts that open must read
 * are tokenized: the content types, the relationships, the main part, and for Word every XML part. A Word
 * file's or a deck's same bytes asked for again, as each check of a save asks, are the document they opened as; what was refused is
 * opened anew, and so is what a caller counts the work of (`meter`). `before`: the parts a caller has read.
 */
export const openPackage = (
  bytes: Uint8Array,
  limits: OpenLimits,
  accept: readonly PackageKind[] = WORD_ONLY,
  meter?: WorkMeter,
  before?: ReadBefore,
): OpenResult => atOnce(openSteps(bytes, limits, accept, meter, before));

/** As openPackage, in steps. */
export function* openSteps(
  bytes: Uint8Array,
  limits: OpenLimits,
  accept: readonly PackageKind[] = WORD_ONLY,
  meter?: WorkMeter,
  before?: ReadBefore,
): Steps<OpenResult> {
  const had = meter === undefined ? openedBefore(bytes, limits, accept) : undefined;
  if (had !== undefined) return { ok: true, doc: had };
  // The document keeps views into these bytes, so it owns a copy and stays a value whatever the caller does next.
  const own = STILL.has(bytes) ? bytes : new Uint8Array(bytes);
  const like = meter !== undefined ? (): null => null : accept.includes("presentation") ? partOfLast(limits) : likeBefore(limits);
  const opened = yield* openedAnew(own, limits, accept, meter ?? workMeter(), before ?? like);
  if (meter === undefined && opened.ok) {
    OWNED.set(opened.doc, own);
    last = [new WeakRef(opened.doc), ...last].slice(0, LAST);
  }
  return opened;
}

/**
 * openPackage for a file made from another that is open, or that one was made from: each part that holds the same bytes
 * is the other's own, and one that says something else is read only where the two differ. What it answers is the same.
 */
export const openBeside = (bytes: Uint8Array, limits: OpenLimits, accept: readonly PackageKind[], near: OpenDocument): OpenResult => atOnce(besideSteps(bytes, limits, accept, near));

/** As openBeside, in steps. */
export function* besideSteps(bytes: Uint8Array, limits: OpenLimits, accept: readonly PackageKind[], near: OpenDocument): Steps<OpenResult> {
  const meter = workMeter();
  return yield* openedAnew(new Uint8Array(bytes), limits, accept, meter, partsLike(near, limits, meter));
}

/** The parts of another file as those of `near`, where they hold the same bytes or say much the same. */
export function partsLike(near: OpenDocument, limits: OpenLimits, meter: WorkMeter = workMeter()): ReadBefore {
  const m = model(near);
  return (entry, contentType) => {
    const at = m.index.get(partKey(partNameOf(entry.name)));
    const s = at === undefined ? undefined : m.slots[at];
    if (s === undefined || s.entry === null || s.part.contentType !== contentType || s.part.name !== partNameOf(entry.name) || !sameLimits(m.limits, limits)) return null;
    if (s.data === null && s.entry.crc === entry.crc && s.entry.size === entry.size) return s.part;
    if (s.part.xml === null) return null;
    const read = decodeEntry(entry, s.part.name, limits, meter, decodePart);
    const again = read.ok && read.xml.encoding === s.part.xml.encoding ? s.part.xml.withText(read.xml.text, meter) : null;
    return again === null ? null : { name: s.part.name, contentType, xml: again };
  };
}

function* openedAnew(
  bytes: Uint8Array,
  limits: OpenLimits,
  accept: readonly PackageKind[],
  meter: WorkMeter,
  before: ReadBefore,
): Steps<OpenResult> {
  const compound = compoundRefusal(bytes, accept, meter);
  if (compound !== null) return { ok: false, refusal: compound };
  const zip = readZip(bytes, limits, meter);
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
  /** The parts that are no XML though their type or name says so, each with why. */
  const unread = new Map<PartName, PackageRefusal>();
  for (const [k, entry] of entries.entries()) {
    yield;
    const name = partNameOf(entry.name);
    const contentType = k === typesAt || entry.folder ? null : contentTypeOf(types.types, name);
    const had = k === typesAt || entry.folder ? null : before(entry, contentType);
    if (had !== null) {
      slots.push({ part: had, entry, data: null });
      continue;
    }
    let xml: LazyXml | null = k === typesAt ? typesXml.xml : null;
    if (k !== typesAt && !entry.folder && isXmlPart(name, contentType)) {
      const bytes = entryBytes(entry, limits, meter);
      if (!bytes.ok) return bytes;
      const r = decodePart(name, bytes.bytes, meter);
      if (r.ok) xml = r.xml;
      else unread.set(name, r.refusal);
    } else if (k !== typesAt) {
      const r = entryBytes(entry, limits, meter);
      if (!r.ok) return r;
    }
    slots.push({ part: { name, contentType, xml }, entry, data: null });
  }
  const { comment, trailing } = zip.archive;
  const made = yield* assembleSteps(slots, types.types, { comment, trailing, limits }, accept, meter);
  for (const [name, refusal] of unread) if (!made.ok || !isStray(model(made.doc).relationships, name)) return { ok: false, refusal };
  return made;
}

function tokenized(s: Slot, meter: WorkMeter): XmlRead {
  return s.part.xml === null
    ? refuse("missing_part", `${s.part.name} has no XML`)
    : s.part.xml.tokenize(meter);
}

/** A relationships part's own, read once: a part no edit touched is the same object in every draft. */
const RELATIONSHIPS = new WeakMap<XmlPart, readonly Relationship[]>();
const NONE: readonly Relationship[] = [];

function readRelationships(
  slots: readonly Slot[],
  meter: WorkMeter,
): ReadonlyMap<string, readonly Relationship[]> | PackageRefusal {
  const relationships = new Map<string, readonly Relationship[]>();
  for (const s of slots) {
    const source = relationshipsSource(s.part.name);
    if (source === undefined || s.part.xml === null) continue;
    const key = source === null ? "" : partKey(source);
    const had = RELATIONSHIPS.get(s.part.xml);
    if (had !== undefined) {
      relationships.set(key, had);
      continue;
    }
    const t = tokenized(s, meter);
    if (!t.ok) return t.refusal;
    const r = parseRelationships(t.xml.tokens, source);
    if (!r.ok) return { reason: "xml_malformed", detail: `${s.part.name}: ${r.detail}` };
    RELATIONSHIPS.set(s.part.xml, r.relationships);
    relationships.set(key, r.relationships);
  }
  return relationships;
}

/** A whole document that Word takes into this one as it opens it, of any format, though its type may name it as XML. */
const CHUNK = /\/aFChunk$/u;
/** Whether nothing in the package leads to this part, or only as to a whole document to take in: it is kept as the bytes it is. */
const isStray = (relationships: ReadonlyMap<string, readonly Relationship[]>, name: PartName): boolean =>
  relationshipsSource(name) === undefined && ![...relationships.values()].flat().some((r) => r.part !== null && !CHUNK.test(r.type) && partKey(r.part) === partKey(name));

/** A deck's slots, each XML part read under Office's prefixes whatever program wrote it; its own bytes stay beside. */
const inOfficeNames = (slots: readonly Slot[], meter: WorkMeter): readonly Slot[] =>
  slots.map((s) => {
    const xml = s.part.xml?.inOfficeNames(meter) ?? null;
    return xml === s.part.xml ? s : { ...s, part: { ...s.part, xml } };
  });

/** What these bytes are by the list of their parts' types, nothing else of them read; null for none of the three kinds. */
export function kindOfBytes(bytes: Uint8Array, limits: OpenLimits): PackageKind | null {
  const meter = workMeter();
  const zip = readZip(bytes, limits, meter);
  const listed = zip.ok ? zip.archive.entries.find((e) => partKey(e.name) === partKey(CONTENT_TYPES_PART)) : undefined;
  if (listed === undefined) return null;
  const xml = decodeEntry(listed, CONTENT_TYPES_PART, limits, meter, readPart);
  const types = xml.ok ? parseContentTypes(xml.xml.tokens) : xml;
  if (!types.ok) return null;
  const { named, defaults } = types.types;
  return [...named.values(), ...defaults.values()].map((type) => kindOfMain(type.toLowerCase())).find((kind) => kind !== null) ?? null;
}

export const assemble = (
  given: readonly Slot[],
  types: ContentTypes,
  container: Container,
  accept: readonly PackageKind[],
  meter: WorkMeter,
): PackageResult => atOnce(assembleSteps(given, types, container, accept, meter));

function* assembleSteps(
  given: readonly Slot[],
  types: ContentTypes,
  container: Container,
  accept: readonly PackageKind[],
  meter: WorkMeter,
): Steps<PackageResult> {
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
  const read = main.part.xml === null ? tokenized(main, meter) : yield* main.part.xml.tokenizeSteps(meter);
  if (!read.ok) return read;
  const slots = [...(kind === "presentation" ? inOfficeNames(given, meter) : given)];
  if (TOKENIZED_AT_OPEN.has(kind))
    for (const [k, s] of slots.entries()) {
      const r = s.part.xml === null ? null : yield* s.part.xml.tokenizeSteps(meter);
      if (r?.ok !== false) continue;
      if (!isStray(relationships, s.part.name)) return r;
      slots[k] = { ...s, part: { ...s.part, xml: null } };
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

/** `doc` written and opened again, by `before` as openPackage says. */
export function* openedAsWritten(doc: OpenDocument, limits: OpenLimits, before: ReadBefore): Steps<OpenResult> {
  const bytes = savePackage(doc);
  yield;
  STILL.add(bytes);
  const opened = yield* openSteps(bytes, limits, [model(doc).kind], undefined, before);
  if (opened.ok) WRITTEN.set(opened.doc, bytes);
  return opened;
}

/** Writes the package. An entry that was not edited is copied as the raw bytes it was read as. Nobody changes what it gives. */
export function savePackage(doc: OpenDocument, meter?: WorkMeter): Uint8Array {
  const had = meter === undefined ? WRITTEN.get(doc) : undefined;
  if (had !== undefined) return had;
  const anew = written(doc, meter);
  // A file nothing was changed in is written as it was, and its bytes are held already.
  const own = OWNED.get(doc);
  const bytes = own !== undefined && isSame(own, anew) ? own : anew;
  if (meter === undefined) WRITTEN.set(doc, bytes);
  return bytes;
}

/** The bytes that a part was packed from, by the part, which a file opened beside the one written has too. */
const PACKED_FROM = new WeakMap<LazyXml, Uint8Array>();
/** The bytes a slot's part had when it was packed last, some edits ago or in the file it was read from; null for none known. */
export function lastPacked({ part, data, before = null }: Slot): Uint8Array | null {
  if (data !== null && isInPieces(data)) return data;
  return before ?? (part.xml === null ? null : (PACKED_FROM.get(part.xml) ?? null));
}

function written(doc: OpenDocument, meter: WorkMeter | undefined): Uint8Array {
  const m = model(doc);
  const entries = m.slots.map((s): WriteEntry =>
    s.data === null && s.entry !== null
      ? { kind: "copy", entry: s.entry }
      : {
          kind: "data",
          name: itemNameOf(s.part.name),
          data: s.data ?? new Uint8Array(0),
          before: s.before ?? null,
          like: s.entry,
        },
  );
  const bytes = writeZip(entries, m.comment, m.trailing, meter);
  for (const { part, data } of m.slots) if (data !== null && part.xml !== null && isInPieces(data)) PACKED_FROM.set(part.xml, data);
  return bytes;
}

/** The parts in archive order. */
export function packageParts(doc: OpenDocument): readonly PackagePart[] {
  return model(doc)
    .slots.filter((s) => !isFolder(s))
    .map((s) => s.part);
}

export function slotOf(doc: OpenDocument, name: string): Slot | undefined {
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
  return model(doc).relationships.get(source === null ? "" : partKey(source)) ?? NONE;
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
