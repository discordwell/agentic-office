// New revision ids: every one is above the highest id a raw scan finds in any XML part, parsed or not, so a
// new revision never takes the id of a reviewer's revision hidden in markup the model does not read; and above the
// highest the turn's base held (ApplyContext.floor), so it never takes the id of one a decision earlier in the turn
// took out, which the turn's checks and receipts still name.
import type { OpenDocument } from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { LazyXml, packageParts, type XmlPart } from "../../opc/index.ts";
import { earlier, others, type XmlTokens } from "../../xml/index.ts";
import { workMeter } from "../../xml/meter.ts";

/** Any attribute whose local name is id, with an integer value: w:id, a bookmark's, a drawing's, under any prefix. */
const ID_ATTRIBUTE = /(?:^|[\s<])(?:[A-Za-z_][\w.-]*:)?id\s*=\s*(["'])\s*(-?\d{1,15})\s*\1/g;

/** How many times a text holds each id. */
function count(into: Map<number, number>, text: string, by: 1 | -1): void {
  for (const m of text.matchAll(ID_ATTRIBUTE)) {
    const id = Number(m[2]);
    const now = (into.get(id) ?? 0) + by;
    if (now === 0) into.delete(id);
    else into.set(id, now);
  }
}
/** Counts the ids in tokens [from, to) of a part: none stands in two tokens. */
const countIn = (into: Map<number, number>, t: XmlTokens, from: number, to: number, by: 1 | -1): void =>
  // The text goes on from a tag's end, as in the part.
  count(into, `>${t.source.slice(t.start[from], t.start[to])}`, by);

/** The tokens of a part where they have been read and are well formed: of no other is another a draft. */
function tokensOf(xml: XmlPart): XmlTokens | null {
  if (!(xml instanceof LazyXml)) return xml.tokens;
  const read = xml.tokenized ? xml.tokenize(workMeter()) : null;
  return read?.ok === true ? read.xml.tokens : null;
}

const IDS = new WeakMap<XmlPart | XmlTokens, ReadonlyMap<number, number>>();

/** The ids of a part, each with how often it stands there: those of an earlier draft, less what is gone, and what is new. */
function idsIn(xml: XmlPart): ReadonlyMap<number, number> {
  const t = tokensOf(xml);
  const had = IDS.get(t ?? xml);
  if (had !== undefined) return had;
  const from = t === null ? null : earlier(t, (was) => {
    const ids = IDS.get(was);
    return ids === undefined ? undefined : { was, ids };
  });
  const ids = new Map(from?.was.ids);
  if (t === null || from === null) count(ids, xml.text, 1);
  else {
    const { was } = from.was;
    for (const [a, b] of others(from.copied, was.count, (c) => c.from)) countIn(ids, was, a, b, -1);
    for (const [a, b] of others(from.copied, t.count, (c) => c.at)) countIn(ids, t, a, b, 1);
  }
  IDS.set(t ?? xml, ids);
  return ids;
}

export function maxPackageId(doc: OpenDocument): number {
  let max = 0;
  for (const part of packageParts(doc)) if (part.xml !== null) for (const id of idsIn(part.xml).keys()) max = Math.max(max, id);
  return max;
}

/** The floor of a write's new ids: the highest id the document holds, or `floor` where that is higher. */
export const idFloor = (doc: OpenDocument, floor = 0): number => Math.max(maxPackageId(doc), floor);

/** Hands out ids above a floor, in order, and remembers each one as a revision key. */
export class RevisionIds {
  private last: number;
  readonly keys: RevisionKey[] = [];

  constructor(floor: number) {
    this.last = floor;
  }

  next(): number {
    this.last += 1;
    this.keys.push(`rev:${this.last}` as RevisionKey);
    return this.last;
  }

  /**
   * An id above the floor that names no revision of the turn: the second half of a revision an edit splits, which
   * stays the change of whoever wrote it, or a bookmark's (add_bookmark).
   */
  unrecorded(): number {
    this.last += 1;
    return this.last;
  }
}
