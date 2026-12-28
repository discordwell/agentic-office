// New revision ids: every one is above the highest id a raw scan finds in any XML part, parsed or not, so a
// new revision never takes the id of a reviewer's revision hidden in markup the model does not read; and above the
// highest the turn's base held (ApplyContext.floor), so it never takes the id of one a decision earlier in the turn
// took out, which the turn's checks and receipts still name.
import type { OpenDocument } from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { LazyXml, packageParts, type XmlPart } from "../../opc/index.ts";

/** Any attribute whose local name is id, with an integer value: w:id, a bookmark's, a drawing's, under any prefix. */
const ID_ATTRIBUTE = /(?:^|[\s<])(?:[A-Za-z_][\w.-]*:)?id\s*=\s*(["'])\s*(-?\d{1,15})\s*\1/g;

const highest = (text: string): number => {
  let max = 0;
  for (const m of text.matchAll(ID_ATTRIBUTE)) max = Math.max(max, Number(m[2]));
  return max;
};
const HIGHEST = new WeakMap<XmlPart, number>();

/** The highest id of a part: that of the draft before, where it is still there, or one of the new text's. */
function highestIn(xml: XmlPart): number {
  const had = HIGHEST.get(xml);
  if (had !== undefined) return had;
  const from = xml instanceof LazyXml ? xml.madeOf : null;
  const before = from?.was.deref();
  let max: number | null = null;
  if (from !== null && before !== undefined) {
    // The text of a stretch goes on from a tag's end, as in the part.
    const [was, gone, fresh] = [highestIn(before), ...[from.gone, from.fresh].map((x) => Math.max(0, ...x.map((t) => highest(`>${t}`))))];
    if (gone !== was) max = Math.max(was, fresh ?? 0);
  }
  max ??= highest(xml.text);
  HIGHEST.set(xml, max);
  return max;
}

export function maxPackageId(doc: OpenDocument): number {
  let max = 0;
  for (const part of packageParts(doc)) if (part.xml !== null) max = Math.max(max, highestIn(part.xml));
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
