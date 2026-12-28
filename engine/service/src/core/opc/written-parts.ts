// The last look at a file before it takes the place of the one on disk: each XML part the save wrote is parsed as Word,
// Excel and PowerPoint parse it, namespaces too, and so are the .rels and .vml parts, which no reader of the core tokenizes
// at every save. One part that does not parse and the program that opens the file stops at it or offers a repair, as it
// does where mc:Ignorable or mc:Choice names a prefix nothing binds. A part the save left alone is never judged. One that
// did not parse before, as drawings of controls Office wrote do not, may stay so, stopped at by the same fault, and so may
// a new one copied from such a part, as a copied slide's is.
// A relationship or a content type that parses and is of no namespace, or another's, is as lost to that program as one
// that does not parse, so it is named here too.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attribute, attributesOf, childElements, isElement, localName, namespaceOf, prefixOf, resolvePrefix, tagName, tokenAt } from "../xml/access.ts";
import { workMeter, type WorkMeter } from "../xml/meter.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { partStops, tablesAlike, type HeldParts, type Stop } from "./excel-stops.ts";
import { entryBytes } from "./inflate.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import { openedBefore, packagePart, type XmlPart } from "./package.ts";
import { partNameOf } from "./part-name.ts";
import { LazyXml, readPart } from "./xml-part.ts";
import { readZip, type ZipEntry } from "./zip-read.ts";

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
/** The attributes whose value lists prefixes, or names under them (ECMA-376 Part 3). */
const LISTS = /\b(?:Ignorable|MustUnderstand|ProcessContent|Requires)(?=\s*=)/gu;
const READ = /\.(?:xml|rels|vml)$/iu;

export interface UnreadPart {
  readonly part: PartName;
  /** Why it does not parse, "/xl/drawings/vmlDrawing1.vml: line 1, column 40: prefix v is not bound". */
  readonly detail: string;
}

/** The archive's entries by name; none for bytes that are no archive, a PDF's. */
function entriesOf(bytes: Uint8Array, meter: WorkMeter): Map<string, ZipEntry> {
  const read = readZip(bytes, DEFAULT_LIMITS, meter);
  return new Map(read.ok ? read.archive.entries.map((e) => [e.name, e] as const) : []);
}

/** The lists that say what each part is and which one a part names: every entry is of the list's own namespace. */
const LIST = /\.rels$|^\[Content_Types\]\.xml$/iu;

/** An entry of such a list that another namespace holds, or none, which a program passes over as if it were not there. */
function strayEntry(t: XmlTokens): string | null {
  const own = namespaceOf(t, t.root);
  const stray = childElements(t, t.root).find((i) => namespaceOf(t, i) !== own);
  return stray === undefined ? null : `the ${localName(tagName(t, stray))} "${attribute(t, stray, "Id") ?? attribute(t, stray, "PartName") ?? ""}" is not of the list's namespace`;
}

/** The first prefix that markup compatibility names in the part and nothing round it binds. */
function unboundName(t: XmlTokens): string | null {
  for (const m of t.source.matchAll(LISTS)) {
    const el = tokenAt(t, m.index);
    const a = isElement(t, el) ? attributesOf(t, el).find((x) => localName(x.name) === m[0]) : undefined;
    if (a === undefined) continue;
    const of = prefixOf(a.name);
    if ((of === "" ? namespaceOf(t, el) : resolvePrefix(t, el, of)) !== MC) continue;
    const names = a.raw.split(/\s+/u).filter((n) => n !== "");
    const lost = names.map((n) => n.split(":")[0] ?? "").find((p) => resolvePrefix(t, el, p) === undefined);
    if (lost !== undefined) return `prefix ${lost} is not bound, and ${a.name} names it`;
  }
  return null;
}

/** An entry read as XML, or why it does not read. */
function readEntry(entry: ZipEntry, name: PartName, meter: WorkMeter): XmlTokens | string {
  const data = entryBytes(entry, DEFAULT_LIMITS, meter);
  if (!data.ok) return data.refusal.detail;
  const read = readPart(name, data.bytes, meter);
  return read.ok ? read.xml.tokens : read.refusal.detail;
}

/** An entry's tokens, or why a program would not read it whole: it does not parse as XML, an entry of a list is lost, or a name in it is. `known`: its tokens, where it was read. */
type Read = { readonly t: XmlTokens } | { readonly fault: string };

function readOf(entry: ZipEntry, meter: WorkMeter, known?: XmlTokens): Read {
  const name = partNameOf(entry.name);
  const read = known ?? readEntry(entry, name, meter);
  if (typeof read === "string") return { fault: read };
  const t = read;
  const lost = (LIST.test(entry.name) ? strayEntry(t) : null) ?? unboundName(t);
  return lost === null ? { t } : { fault: `${name}: ${lost}` };
}

/**
 * A sheet's tokens without its rows, each piece of which was found well formed as it was written: for what a program
 * stops at, the rows say nothing, unless a new one names a prefix.
 */
function roundOf(xml: LazyXml, old: XmlPart | null | undefined): XmlTokens {
  const before = new Set(old instanceof LazyXml && old.isPieced ? old.pieced?.pieces : []);
  const names = xml.pieced?.pieces.some((p) => !before.has(p) && p.text.search(LISTS) >= 0) ?? true;
  return names ? xml.tokens : xml.round.tokens;
}

/** The archive's parts as the rules for workbooks ask for others beside the one at hand, each of those read once. */
function heldParts(entries: ReadonlyMap<string, ZipEntry>, meter: WorkMeter, readAs: (entry: ZipEntry) => XmlTokens | undefined = () => undefined): HeldParts {
  const read = new Map<string, XmlTokens | null>();
  const tokens = (name: string): XmlTokens | null => {
    const entry = entries.get(name);
    const r = entry === undefined ? null : readOf(entry, meter, readAs(entry));
    return r !== null && "t" in r ? r.t : null;
  };
  return {
    names: [...entries.keys()],
    tokens(name) {
      if (!read.has(name)) read.set(name, tokens(name));
      return read.get(name) ?? null;
    },
  };
}

/** A fault without its part, its place and a relationship's number, which an edit before it moves; the x14 a prefix is stays. */
const kindOf = (fault: string): string => fault.replace(/^\S+: /u, "").replace(/\b(rId)?\d+\b/gu, "0");
const endOf = (e: ZipEntry): string => e.name.slice(e.name.lastIndexOf(".")).toLowerCase();

const isBook = (entries: ReadonlyMap<string, ZipEntry>): boolean => [...entries.keys()].some((n) => n.startsWith("xl/"));

/** The parts `after` holds otherwise than `before`, or anew; of a workbook that lost a part each list that may name it too. */
function* written(before: ReadonlyMap<string, ZipEntry>, after: ReadonlyMap<string, ZipEntry>): Generator<ZipEntry> {
  const lost = isBook(after) && [...before.keys()].some((n) => !after.has(n));
  for (const e of after.values()) {
    const old = before.get(e.name);
    const same = old?.crc === e.crc && old.size === e.size;
    if (READ.test(e.name) && (!same || (lost && e.name.endsWith(".rels")))) yield e;
  }
}

/** The first of the stops the workbook did not have before. */
function newStop(stops: readonly Stop[], before: ReadonlyMap<string, ZipEntry>, meter: WorkMeter): UnreadPart | null {
  if (stops.length === 0) return null;
  const was = heldParts(before, meter);
  const had = new Set([...tablesAlike(was)].map((s) => kindOf(s.detail)));
  for (const e of before.values()) {
    const read = READ.test(e.name) ? readOf(e, meter) : null;
    if (read !== null && "t" in read) for (const detail of partStops(e.name, read.t, was)) had.add(kindOf(detail));
  }
  const found = stops.find((s) => !had.has(kindOf(s.detail)));
  return found === undefined ? null : { part: partNameOf(found.name), detail: found.detail };
}

/**
 * The first part a save wrote that no program opens whole, where the file held none such before; null where each one is.
 * `saved`: the document that `now` was saved from, whose parts are read already.
 */
export function unreadPart(was: Uint8Array, now: Uint8Array, saved?: OpenDocument): UnreadPart | null {
  const meter = workMeter();
  const before = entriesOf(was, meter);
  const after = entriesOf(now, meter);
  // A save has opened these very bytes, and read each part of them, before it asks here.
  const kinds = ["wordprocessing", "spreadsheet"] as const;
  const [had, opened] = [openedBefore(was, DEFAULT_LIMITS, kinds), saved ?? openedBefore(now, DEFAULT_LIMITS, kinds)];
  const readAs = (entry: ZipEntry): XmlTokens | undefined => {
    const xml = opened === undefined ? undefined : packagePart(opened, partNameOf(entry.name))?.xml;
    const old = had === undefined ? undefined : packagePart(had, partNameOf(entry.name))?.xml;
    if (!(xml instanceof LazyXml)) return undefined;
    return xml.isPieced ? roundOf(xml, old) : xml.tokens;
  };
  const faultOf = (e: ZipEntry): string => {
    const read = readOf(e, meter);
    return "t" in read ? "" : read.fault;
  };
  const book = isBook(after) ? heldParts(after, meter, readAs) : null;
  const stops: Stop[] = [];
  for (const entry of written(before, after)) {
    const read = readOf(entry, meter, readAs(entry));
    if ("t" in read) {
      if (book !== null) for (const detail of partStops(entry.name, read.t, book)) stops.push({ name: entry.name, detail });
      continue;
    }
    const old = before.get(entry.name);
    const from = old === undefined ? [...before.values()].filter((e) => endOf(e) === endOf(entry)) : [old];
    if (!from.some((e) => kindOf(faultOf(e)) === kindOf(read.fault))) return { part: partNameOf(entry.name), detail: read.fault };
  }
  return book === null ? null : newStop([...stops, ...tablesAlike(book)], before, meter);
}
