// The element of a new row in a tagged file: that of the row it is printed like, built again without its words, so a
// contents entry is an entry of its list, a table's row has its cells and a point its mark, each new letter in the
// element its neighbour's stand in.
import type { ObjRef } from "@agentic-office/types";
import { dictOf, nameOf, numOf, pdfArray, pdfDict, pdfName, pdfNum, pdfRef, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at } from "../read/index.ts";

/** The tree as a change of it reads and writes it. */
export interface Tree {
  readonly doc: ObjectDoc;
  readonly root: ObjRef;
  now(ref: ObjRef): PdfValue | null;
  kidsOf(ref: ObjRef): readonly PdfValue[];
  roleOf(ref: ObjRef): string;
  hold(): { ref: ObjRef; fill: (value: PdfValue) => void };
}
/** The marks and the links a new row's element is to hold, by the element or link of the row it is like. */
export interface Holds {
  readonly page: ObjRef;
  readonly marks: ReadonlyMap<ObjRef, readonly number[]>;
  readonly links: ReadonlyMap<ObjRef, ObjRef>;
}
export interface MadeRow {
  readonly ref: ObjRef;
  /** The new element that stands for each of the row's. */
  readonly elements: ReadonlyMap<ObjRef, { readonly ref: ObjRef; readonly type: string }>;
  /** The element of each new link. */
  readonly links: ReadonlyMap<ObjRef, ObjRef>;
}

/** What is one row, whatever stands in it; and a table's cells, which stay where they are empty. */
const ROW: ReadonlySet<string> = new Set(["TR", "LI", "TOCI"]);
const CELL: ReadonlySet<string> = new Set(["TD", "TH"]);
const DEEP = 32;
/** What an element says of its look and place, and not of its own words. */
const KEPT = ["A", "C", "NS", "R"];

const parentOf = (t: Tree, ref: ObjRef): ObjRef | null => refOf(dictOf(t.now(ref))?.get("P"));
function upFrom(t: Tree, ref: ObjRef): ObjRef[] {
  const out: ObjRef[] = [];
  for (let at: ObjRef | null = ref; at !== null && at !== t.root && out.length < DEEP; at = parentOf(t, at)) out.push(at);
  return out;
}

/** A kid of an element that is marked content: its number and, where it names one, its page. */
function markOf(t: Tree, kid: PdfValue): { readonly mcid: number; readonly page: ObjRef | null } | null {
  if (kid.t === "num") return { mcid: kid.v, page: null };
  const d = dictOf(kid.t === "ref" ? t.now(kid.v) : kid);
  return d === null || nameOf(d.get("Type")) !== "MCR" ? null : { mcid: numOf(at(t.doc, kid, "MCID")) ?? -1, page: refOf(d.get("Pg")) };
}
const linkOf = (t: Tree, kid: PdfValue): ObjRef | null => {
  const d = dictOf(kid.t === "ref" ? t.now(kid.v) : kid);
  return d !== null && nameOf(d.get("Type")) === "OBJR" ? refOf(d.get("Obj")) : null;
};
const elementOf = (t: Tree, kid: PdfValue): ObjRef | null => (kid.t === "ref" && dictOf(t.now(kid.v))?.has("S") === true ? kid.v : null);

/** Whether an element holds no marks but the row's own. */
function alone(t: Tree, ref: ObjRef, page: ObjRef, own: ReadonlySet<number>, depth = 0): boolean {
  const here = refOf(dictOf(t.now(ref))?.get("Pg"));
  return t.kidsOf(ref).every((kid) => {
    const mark = markOf(t, kid);
    if (mark !== null) return (mark.page ?? here ?? page) === page && own.has(mark.mcid);
    const element = elementOf(t, kid);
    return element === null || (depth < DEEP && alone(t, element, page, own, depth + 1));
  });
}

/** The element of a row whose letters stand in `elements`, `own` their marks; null where it has none for itself. */
export function rowElement(t: Tree, elements: readonly ObjRef[], page: ObjRef, own: ReadonlySet<number>): ObjRef | null {
  const [first, ...others] = elements.map((e) => upFrom(t, e));
  const shared = first?.filter((e) => others.every((up) => up.includes(e))) ?? [];
  const row = shared.find((e) => ROW.has(t.roleOf(e)));
  if (row !== undefined) return row;
  let best: ObjRef | null = null;
  for (const e of shared) {
    if (!alone(t, e, page, own)) break;
    best = e;
  }
  return best;
}

/** The element `from` built again under `parent` with what `holds` gives it; null where that is nothing. */
export function rowLike(t: Tree, from: ObjRef, parent: ObjRef, holds: Holds): MadeRow | null {
  const elements = new Map<ObjRef, { readonly ref: ObjRef; readonly type: string }>();
  const links = new Map<ObjRef, ObjRef>();
  const build = (e: ObjRef, over: ObjRef, depth: number): ObjRef | null => {
    const { ref, fill } = t.hold();
    const d = dictOf(t.now(e));
    let marks = holds.marks.get(e) ?? [];
    const kids = t.kidsOf(e).flatMap((kid): PdfValue[] => {
      if (markOf(t, kid) !== null) {
        const mine = marks;
        marks = [];
        return mine.map(pdfNum);
      }
      const link = holds.links.get(linkOf(t, kid) ?? ("" as ObjRef));
      if (link !== undefined) {
        links.set(link, ref);
        return [pdfDict([["Type", pdfName("OBJR")], ["Obj", pdfRef(link)], ["Pg", pdfRef(holds.page)]])];
      }
      const element = elementOf(t, kid);
      const made = element === null || depth >= DEEP ? null : build(element, ref, depth + 1);
      return made === null ? [] : [pdfRef(made)];
    });
    if (kids.length === 0 && !CELL.has(t.roleOf(e))) return null;
    const held = kids.some((k) => k.t === "dict");
    // A link's element with no link is a stretch of words.
    const type = t.roleOf(e) === "Link" && !held ? "Span" : (nameOf(d?.get("S")) ?? "P");
    const kept = KEPT.flatMap((k) => (d?.get(k) === undefined ? [] : [[k, d.get(k) as PdfValue] as const]));
    fill(pdfDict([["Type", pdfName("StructElem")], ["S", pdfName(type)], ["P", pdfRef(over)], ["Pg", pdfRef(holds.page)], ...kept, ["K", pdfArray(kids)]]));
    elements.set(e, { ref, type });
    return ref;
  };
  const ref = build(from, parent, 0);
  return ref === null ? null : { ref, elements, links };
}
