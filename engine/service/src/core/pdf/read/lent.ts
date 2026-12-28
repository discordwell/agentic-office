// Page reads one file lends another. A program that changes a PDF and writes it anew keeps nearly every page as it was,
// under object numbers of its own, so to hold the two files against each other would read each page twice. A page whose
// content and what it names of its resources are those of the other file's page, value for value through every object
// they reach, and whose boxes are, draws the same characters and objects: its read is taken over, its fonts under their
// numbers here. Only a caller that names the other file gets this (reuse.ts has the file a save was built on).
import type { ObjRef } from "@agentic-office/types";
import { PDF_NULL, dictOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { fontNamed } from "./font-name.ts";
import { fontRefs } from "./fonts.ts";
import type { LineInfo } from "./lines.ts";
import type { PageRead } from "./page-read.ts";
import { contentStreams, type PageNode } from "./pages.ts";
import { keptReads } from "./reuse.ts";
import { storedOf } from "./stored.ts";
import { at, catalogOf, nameAt } from "./values.ts";

/** What of a dictionary is not drawn: what it hangs from, and a length that is that of the data itself. */
const UNDRAWN: ReadonlySet<string> = new Set(["Parent", "Length"]);
const DEEP = 64;
/** Pages of the other file held against one page, those of as much content. */
const TRIES = 4;

/** Numbers a program that keeps them in 32 bits writes back are this near, of their size. */
const NEAR = 1e-6;
const sameNumber = (a: number, b: number): boolean => a === b || Math.abs(a - b) <= NEAR * Math.max(Math.abs(a), Math.abs(b));

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean => {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
};

/** How a page's values are those of a page of the other file. */
interface Same {
  /** Which object here stands for each of the other file's. */
  readonly stands: ReadonlyMap<ObjRef, ObjRef>;
  /** The names that the resources of one of the two pages alone give to something. */
  readonly unshared: readonly string[];
}

const ref = (doc: ObjectDoc, v: PdfValue): PdfValue => (v.t === "ref" ? (doc.get(v.v) ?? PDF_NULL) : v);
const keysOf = (a: PdfDict | null, b: PdfDict | null): string[] => [...new Set([...(a?.keys() ?? []), ...(b?.keys() ?? [])])];

/** Tells whether what a page of `a` draws with is what one of `b` draws with; null where it is not. */
function through(a: ObjectDoc, b: ObjectDoc): (x: PageNode, y: PageNode) => Same | null {
  const [known, stands] = [new Set<string>(), new Map<ObjRef, ObjRef>()];
  return (px, py) => {
    const met = new Map<string, readonly [ObjRef, ObjRef]>();
    const same = (x: PdfValue, y: PdfValue, depth: number): boolean => {
      if (depth > DEEP) return false;
      if (x.t === "ref" && y.t === "ref") {
        const pair = `${x.v} ${y.v}`;
        if (known.has(pair) || met.has(pair)) return true;
        met.set(pair, [x.v, y.v]);
      }
      if (x.t === "ref" || y.t === "ref") return same(ref(a, x), ref(b, y), depth + 1);
      if (x.t === "num") return y.t === "num" && sameNumber(x.v, y.v);
      if (x.t === "array") return y.t === "array" && x.v.length === y.v.length && x.v.every((v, i) => same(v, y.v[i] ?? PDF_NULL, depth + 1));
      if (x.t === "str") return y.t === "str" && sameBytes(x.v, y.v);
      const [dx, dy] = [dictOf(x), dictOf(y)];
      if (dx === null || dy === null) return x.t === y.t && x.v === y.v;
      if (x.t === "stream" ? y.t !== "stream" || !sameBytes(x.v.raw, y.v.raw) : y.t !== "dict") return false;
      return keysOf(dx, dy).every((k) => UNDRAWN.has(k) || same(dx.get(k) ?? PDF_NULL, dy.get(k) ?? PDF_NULL, depth + 1));
    };
    if (!["Contents", "Group"].every((k) => same(px.dict.get(k) ?? PDF_NULL, py.dict.get(k) ?? PDF_NULL, 0))) return null;
    const unshared: string[] = [];
    for (const kind of keysOf(dictOf(px.resources), dictOf(py.resources))) {
      if (kind === "ProcSet") continue;
      const [dx, dy] = [dictOf(at(a, px.resources, kind)), dictOf(at(b, py.resources, kind))];
      for (const name of keysOf(dx, dy)) {
        const [x, y] = [dx?.get(name), dy?.get(name)];
        if (x === undefined || y === undefined) unshared.push(name);
        else if (!same(x, y, 0)) return null;
      }
    }
    for (const [pair, [x, y]] of met) {
      known.add(pair);
      stands.set(x, y);
    }
    return { stands, unshared };
  };
}

/** Whether a page's content may draw with one of `names`: a form that takes the page's resources for its own may too. */
function mayName(doc: ObjectDoc, node: PageNode, names: readonly string[]): boolean {
  if (names.length === 0) return false;
  const forms = [...(dictOf(at(doc, node.resources, "XObject"))?.values() ?? [])];
  if (forms.some((x) => nameAt(doc, x, "Subtype") === "Form" && at(doc, x, "Resources") === null)) return true;
  return contentStreams(doc, node).some((s) => {
    const data = doc.decoded(s);
    if (!(data instanceof Uint8Array)) return true;
    const text = new TextDecoder("latin1").decode(data);
    // "#" writes a letter of a name by its number.
    return /\/[^\s/<>[\](){}%]*#/u.test(text) || names.some((n) => text.includes(`/${n}`));
  });
}

const boxes = ({ boxes: b, rotate, userUnit }: PageNode): (number | null)[] => [b.media, b.crop, b.trim, b.bleed, b.art].flatMap((x): (number | null)[] => (x === null ? [null] : [...x])).concat(rotate, userUnit);
const samePlaces = (a: PageNode, b: PageNode): boolean => {
  const [x, y] = [boxes(a), boxes(b)];
  return x.length === y.length && x.every((v, i) => v === y[i] || (v !== null && sameNumber(v, y[i] ?? Infinity)));
};
/** The lengths of a page's content streams, which tell most pages apart. */
const lengths = (doc: ObjectDoc, node: PageNode): string => contentStreams(doc, node).map((s) => doc.raw(s).length).join(" ");

/** A file PDFium may read otherwise than the object layer, or whose layers show or not by more than its pages say. */
const unsure = (doc: ObjectDoc): boolean => doc.encryption !== null || doc.xref.repaired || dictOf(catalogOf(doc))?.has("OCProperties") === true;

const withFonts = (l: LineInfo, to: ReadonlyMap<ObjRef, ObjRef>): LineInfo => ({ ...l, spans: l.spans.map((s) => (s.font === null ? s : { ...s, font: to.get(s.font) ?? s.font })) });

/** The read each page of `doc` takes over from a page of `other`, a file read before; null for one that no page of it draws. */
export function lentRead(doc: ObjectDoc, other: ObjectDoc | null): (node: PageNode, index: number) => PageRead | null {
  const reads = other === null ? undefined : keptReads(other);
  if (other === null || reads === undefined || unsure(doc) || unsure(other)) return () => null;
  const same = through(other, doc);
  // A stamp or an answer names the stream it stands in, and a page with nothing on it is read as soon as compared.
  const lends = (r: PageRead): boolean => r.stamps.length === 0 && r.answers.length === 0 && r.chars.length + r.objects.length > 0;
  const byLength = Map.groupBy(
    [...reads.keys()].filter((k) => reads[k] !== undefined && lends(reads[k])),
    (k) => lengths(other, (reads[k] as PageRead).node),
  );
  const lent = new Set<number>();
  /** How far the last page taken over stands from its place in the other file: a page put in moves all after it. */
  let moved = 0;
  const taken = (r: PageRead, node: PageNode, index: number): PageRead | null => {
    if (!samePlaces(r.node, node)) return null;
    const drawn = same(r.node, node);
    if (drawn === null || mayName(doc, node, drawn.unshared)) return null;
    // A character has its font by the first of that name among the page's, which must be the one it was here too.
    const { stands } = drawn;
    const fonts = fontRefs(doc, node.resources);
    for (const name of new Set(r.chars.map((c) => c.font))) {
      const [there, here] = [fontNamed(r.fonts, name), fontNamed(fonts, name)];
      if (there === null ? here !== null : stands.get(there) !== here) return null;
    }
    const lines = new Map(r.lines.map((l) => [l, withFonts(l, stands)]));
    return {
      ...r,
      node,
      fonts,
      lines: [...lines.values()],
      seen: r.seen.flatMap((l) => lines.get(l) ?? []),
      hidden: r.hidden.map((h) => ("page" in h ? { ...h, page: index + 1 } : h)),
      stored: r.stored === null ? null : storedOf(doc, node),
    };
  };
  return (node, index) => {
    const alike = (byLength.get(lengths(doc, node)) ?? []).filter((k) => !lent.has(k));
    const first = [index + moved, index].filter((k) => alike.includes(k));
    for (const k of new Set([...first, ...alike].slice(0, TRIES))) {
      const r = reads[k];
      const read = r === undefined ? null : taken(r, node, index);
      if (read === null) continue;
      lent.add(k);
      moved = k - index;
      return read;
    }
    return null;
  };
}
