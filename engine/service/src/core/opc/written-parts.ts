// The last look at a file before it takes the place of the one on disk: each XML part the save wrote is parsed as Word,
// Excel and PowerPoint parse it, namespaces too, and so are the .rels and .vml parts, which no reader of the core tokenizes
// at every save. One part that does not parse and the program that opens the file stops at it or offers a repair. A part
// the save left alone is never judged. One that did not parse before, as drawings of controls Office wrote do not, may
// stay so, stopped at by the same fault, and so may a new one copied from such a part, as a copied slide's is.
// A relationship or a content type that parses and is of no namespace, or another's, is as lost to that program as one
// that does not parse, so it is named here too.
import type { PartName } from "@agentic-office/types";
import { attribute, childElements, localName, namespaceOf, tagName } from "../xml/access.ts";
import { workMeter, type WorkMeter } from "../xml/meter.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { entryBytes } from "./inflate.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import { partNameOf } from "./part-name.ts";
import { readPart } from "./xml-part.ts";
import { readZip, type ZipEntry } from "./zip-read.ts";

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

/** Why a program would not read the entry whole: it does not parse as XML, or an entry of a list is lost; null else. */
function faultOf(entry: ZipEntry, meter: WorkMeter): string | null {
  const data = entryBytes(entry, DEFAULT_LIMITS, meter);
  if (!data.ok) return data.refusal.detail;
  const name = partNameOf(entry.name);
  const read = readPart(name, data.bytes, meter);
  if (!read.ok) return read.refusal.detail;
  const stray = LIST.test(entry.name) ? strayEntry(read.xml.tokens) : null;
  return stray === null ? null : `${name}: ${stray}`;
}

/** A fault without its part and its place, which an edit before it moves. */
const kindOf = (fault: string): string => fault.replace(/^\S+: /u, "").replace(/\d+/gu, "0");
const endOf = (e: ZipEntry): string => e.name.slice(e.name.lastIndexOf(".")).toLowerCase();

/** The first part `now` holds otherwise than `was`, or anew, that does not parse; null where each one does. */
export function unreadPart(was: Uint8Array, now: Uint8Array): UnreadPart | null {
  const meter = workMeter();
  const before = entriesOf(was, meter);
  for (const entry of entriesOf(now, meter).values()) {
    const old = before.get(entry.name);
    if (!READ.test(entry.name) || (old?.crc === entry.crc && old.size === entry.size)) continue;
    const detail = faultOf(entry, meter);
    if (detail === null) continue;
    const from = old === undefined ? [...before.values()].filter((e) => endOf(e) === endOf(entry)) : [old];
    const had = from.some((e) => kindOf(faultOf(e, meter) ?? "") === kindOf(detail));
    if (!had) return { part: partNameOf(entry.name), detail };
  }
  return null;
}
