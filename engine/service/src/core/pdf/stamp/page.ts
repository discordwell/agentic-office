// A page as a turn's stamps and answers leave it. ao draws its stamps, and the answers it writes in the places a page
// prints for them (core/pdf/answer), in two streams of its own, named by /AOStamp in their dictionaries: "q" before
// the page's own streams, and after them a stream that restores every graphics state the page's content leaves saved
// and ends every marked-content sequence it leaves open, so each is drawn in the page's own space, then each stamp as
// a pagination section, as a header and footer tool writes one, and each answer as a section of its own. A change
// writes that stream whole; with nothing of ao's left, both go, with the fonts ao added to the page's resources. A
// stamp another tool drew is cut from a copy of its stream; no stream of the base is written again, since another page
// may draw it.
import { zlibSync } from "fflate";
import type { ObjRef, Rect, StampAt } from "@agentic-office/types";
import { num, stringOf } from "../fill/appearance.ts";
import type { DrawFont } from "../fill/fonts.ts";
import {
  arrayOf,
  dictOf,
  nameOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  sameValue,
  withKey,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { at, resolve, type PageAnswer, type PageModel, type PageStamp } from "../read/index.ts";
import { userBox, userPoint, type Shown } from "../notes/space.ts";
import { partsOf } from "./read.ts";
import { balanceOf } from "./walk.ts";

/** The key of ao's two streams: /Open on the one that holds "q", /Close on the one that draws the stamps. */
const MARK = "AOStamp";
/** The names ao gives the fonts it adds to a page's resources: its Helvetica, and a replaced stamp's own font. */
const ADDED = /^AO(?:Helv|Font)\d*$/u;

export const openingStream = (): PdfValue =>
  pdfStream([[MARK, pdfName("Open")]], latin1Bytes("q\n"));

/** The page's content streams as its /Contents lists them. */
function contentsOf(doc: ObjectDoc, value: PdfValue): PdfValue[] {
  const c = dictOf(value)?.get("Contents") ?? null;
  const v = c?.t === "ref" ? resolve(doc, c) : c;
  if (c?.t === "ref" && v?.t === "stream") return [c];
  return [...(arrayOf(v) ?? [])];
}

const oursOf = (doc: ObjectDoc, c: PdfValue): string | null =>
  c.t === "ref" ? nameOf(dictOf(doc.get(c.v))?.get(MARK)) : null;

function dataOf(doc: ObjectDoc, c: PdfValue): Uint8Array {
  const d = c.t === "ref" ? doc.decoded(c.v) : null;
  return d instanceof Uint8Array ? d : new Uint8Array();
}

/** The decoded data of a page's own content streams, ao's two left out. */
export const ownData = (doc: ObjectDoc, page: PdfValue | null): Uint8Array[] =>
  page === null
    ? []
    : contentsOf(doc, page)
        .filter((c) => oursOf(doc, c) === null)
        .map((c) => dataOf(doc, c));

/** A stamp to draw: its text in `font` at `size`, its box in display space, its baseline `base` below the box's top. */
export interface Draw {
  readonly at: StampAt;
  readonly box: Rect;
  readonly base: number;
  readonly size: number;
  readonly font: DrawFont;
  /** The font is the one the stamp it replaces was drawn in; else it is ao's Helvetica. */
  readonly kept: boolean;
  readonly text: string;
  /** Drawn white, on a dark page; black where it is left out. */
  readonly white?: boolean;
}

/**
 * A section ao draws in its closing stream, a stamp's or an answer's: its font, whether that is a font the page draws
 * with already, and its marked section with its text set in the font the page's resources name `font`.
 */
export interface Mark {
  readonly font: DrawFont;
  readonly kept: boolean;
  readonly section: (font: string) => string;
}

/** The text matrix that sets a run's baseline from the display point (x, y), in the page's user space. */
export function textMatrix(page: Shown, x: number, y: number): string {
  const [ox, oy] = userPoint(page, x, y);
  const [rx, ry] = userPoint(page, x + 1, y);
  const [ux, uy] = userPoint(page, x, y - 1);
  return [rx - ox, ry - oy, ux - ox, uy - oy, ox, oy].map(num).join(" ");
}

/** The operator that opens what runs in a page's margins, or a stamp, at a place of the page and in a box of it. */
export function paginationOpens(page: Shown, at: StampAt, box: Rect): string {
  const { row, col } = partsOf(at);
  const attached = [
    row === "top" ? "/Top" : row === "bottom" ? "/Bottom" : "",
    col === "left" ? "/Left" : col === "right" ? "/Right" : "",
  ].filter((x) => x !== "");
  const subtype = row === "top" ? " /Subtype /Header" : row === "bottom" ? " /Subtype /Footer" : "";
  const where = attached.length === 0 ? "" : ` /Attached [${attached.join(" ")}]`;
  return `/Artifact <</Type /Pagination${subtype}${where} /BBox [${userBox(page, box).map(num).join(" ")}]>> BDC`;
}

/** One drawn stamp's section, in the page's user space whatever the page's turn. */
function section(page: Shown, d: Draw, font: string): string {
  const tm = textMatrix(page, d.box.x0, d.box.top + d.base);
  const codes = stringOf(d.font, d.font.encode(d.text).codes);
  return [
    paginationOpens(page, d.at, d.box),
    `BT /${font} ${num(d.size)} Tf ${d.white === true ? 1 : 0} g ${tm} Tm ${codes} Tj ET`,
    "EMC",
  ].join("\n");
}

/** A stamp to draw as the mark of its section. */
export const stampMark = (page: Shown, d: Draw): Mark => ({
  font: d.font,
  kept: d.kept,
  section: (font) => section(page, d, font),
});

/** Byte parts joined, each after a line break but the first, with a line break at the end. */
function lines(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length + 1, 0));
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    out[o + p.length] = 0x0a;
    o += p.length + 1;
  }
  return out;
}

/** A stream's data with the byte ranges cut out. */
function cut(data: Uint8Array, ranges: readonly { readonly from: number; readonly to: number }[]) {
  const parts: Uint8Array[] = [];
  let k = 0;
  for (const r of [...ranges].sort((a, b) => a.from - b.from)) {
    parts.push(data.subarray(k, r.from));
    k = Math.max(k, r.to);
  }
  parts.push(data.subarray(k));
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

const DELIMITER = new Set([0x09, 0x0a, 0x0c, 0x0d, 0x20, 0x2f, 0x5b, 0x5d, 0x28, 0x3c, 0x3e]);

/** Whether `data` names `/name` as a whole name. */
function names(data: Uint8Array, name: string): boolean {
  const word = latin1Bytes(`/${name}`);
  for (let i = data.indexOf(0x2f); i >= 0; i = data.indexOf(0x2f, i + 1))
    if (word.every((b, k) => data[i + k] === b) && DELIMITER.has(data[i + word.length] ?? 0x20))
      return true;
  return false;
}

/** The resources a page inherits from the page tree above it. */
function inherited(doc: ObjectDoc, page: PdfValue): PdfValue | null {
  let node = at(doc, page, "Parent");
  for (let depth = 0; node !== null && depth < 32; depth++) {
    const r = at(doc, node, "Resources");
    if (r !== null) return r;
    node = at(doc, node, "Parent");
  }
  return null;
}

const sameEntries = (a: PdfDict, b: PdfDict): boolean =>
  a.size === b.size &&
  [...a].every(([k, v]) => {
    const w = b.get(k);
    return w !== undefined && sameValue(v, w);
  });

/** The page's /Font entries with the fonts the marks name, and the name each mark's font has there. */
function fontsFor(
  doc: ObjectDoc,
  resources: PdfValue | null,
  draws: readonly Mark[],
  helvetica: () => ObjRef,
): { readonly fonts: Map<string, PdfValue>; readonly named: Map<Mark, string> } {
  const fonts = new Map(dictOf(at(doc, resources, "Font")) ?? []);
  const named = new Map<Mark, string>();
  const free = (stem: string): string => {
    let k = 0;
    while (fonts.has(k === 0 ? stem : `${stem}${k}`)) k++;
    return k === 0 ? stem : `${stem}${k}`;
  };
  // The name this page gives ao's Helvetica: one it has, else the one added for the first stamp that needs it.
  let ours = [...fonts].find(
    ([name, v]) => ADDED.test(name) && nameOf(at(doc, v, "BaseFont")) === "Helvetica",
  )?.[0];
  for (const d of draws) {
    if (!d.kept) {
      ours ??= free("AOHelv");
      if (!fonts.has(ours)) fonts.set(ours, pdfRef(helvetica()));
      named.set(d, ours);
      continue;
    }
    // A name written as it reads: one that would need escaping in the content is given a new one.
    const held = [...fonts].find(
      ([name, v]) => /^[\w.+-]+$/u.test(name) && sameValue(v, d.font.entry),
    )?.[0];
    const name = held ?? free("AOFont");
    if (held === undefined) fonts.set(name, d.font.entry);
    named.set(d, name);
  }
  return { fonts, named };
}

/** The new objects a page's change writes: a stream, and the turn's one opening stream and one Helvetica. */
export interface NewObjects {
  readonly stream: (value: PdfValue) => ObjRef;
  readonly opening: () => ObjRef;
  readonly helvetica: () => ObjRef;
}

/** /Resources with `fonts`, or none where the page tree gives the page those very resources. */
function withFonts(doc: ObjectDoc, page: PdfValue, resources: PdfValue | null, fonts: PdfDict) {
  const others = [...(dictOf(resolve(doc, resources)) ?? [])].filter(([k]) => k !== "Font");
  const up = inherited(doc, page);
  const tree = dictOf(resolve(doc, up));
  const treeFonts = dictOf(at(doc, up, "Font")) ?? new Map<string, PdfValue>();
  const treeOthers = new Map([...(tree ?? [])].filter(([k]) => k !== "Font"));
  if (tree !== null && sameEntries(fonts, treeFonts) && sameEntries(new Map(others), treeOthers))
    return pdfDict([...(dictOf(page) ?? [])].filter(([k]) => k !== "Resources"));
  return withKey(page, "Resources", pdfDict([...others, ["Font", pdfDict(fonts)]]));
}

/** A marked section the page's content holds: a stamp, or an answer of ao's, with its bytes where it is whole. */
type Held = PageStamp | PageAnswer;

/**
 * The page dictionary `value` once `cuts` are taken out of its content and `marks` are drawn; `resources` are the ones
 * it draws with, its own or inherited.
 */
export function pageAfter(
  doc: ObjectDoc,
  page: Pick<PageModel, "stamps" | "answers">,
  value: PdfValue,
  resources: PdfValue | null,
  change: { readonly cuts: readonly Held[]; readonly marks: readonly Mark[] },
  make: NewObjects,
): PdfValue {
  const gone = new Set<Held>(change.cuts);
  const kept: Uint8Array[] = [];
  const own: { readonly ref: PdfValue; readonly data: Uint8Array }[] = [];
  let opening: PdfValue | null = null;
  const held: readonly Held[] = [...page.stamps, ...page.answers];
  for (const c of contentsOf(doc, value)) {
    const ours = oursOf(doc, c);
    const here = held.flatMap((s) =>
      s.in !== null && c.t === "ref" && s.in.stream === c.v ? [{ s, in: s.in }] : [],
    );
    if (ours === "Open") opening = c;
    if (ours === "Close")
      for (const h of here.filter((x) => !gone.has(x.s)))
        kept.push(dataOf(doc, c).subarray(h.in.from, h.in.to));
    if (ours !== null) continue;
    const cuts = here.filter((x) => gone.has(x.s)).map((x) => x.in);
    if (cuts.length === 0) {
      own.push({ ref: c, data: dataOf(doc, c) });
      continue;
    }
    const data = cut(dataOf(doc, c), cuts);
    const copy = make.stream(pdfStream([["Filter", pdfName("FlateDecode")]], zlibSync(data)));
    own.push({ ref: pdfRef(copy), data });
  }
  const { fonts, named } = fontsFor(doc, resources, change.marks, make.helvetica);
  const drawn = [...kept, ...change.marks.map((m) => latin1Bytes(m.section(named.get(m) ?? "")))];
  let list = own.map((o) => o.ref);
  if (drawn.length > 0) {
    // Closed in the reverse of the order the page opened them, then ao's own "q".
    const open = balanceOf(own.map((o) => o.data)).open;
    const closing = [...open].reverse().map((x) => (x === "q" ? "Q" : "EMC"));
    const data = lines([...[...closing, "Q"].map((x) => latin1Bytes(x)), ...drawn]);
    const closer = make.stream(pdfStream([[MARK, pdfName("Close")]], data));
    list = [opening ?? pdfRef(make.opening()), ...list, pdfRef(closer)];
  }
  // A font ao added stays while a stamp or the page's own content names it.
  const all = [...drawn, ...own.map((o) => o.data)];
  for (const name of [...fonts.keys()].filter((n) => ADDED.test(n)))
    if (!all.some((d) => names(d, name))) fonts.delete(name);
  const now = withKey(
    value,
    "Contents",
    list.length === 1 ? (list[0] ?? pdfArray(list)) : pdfArray(list),
  );
  const before = dictOf(at(doc, resources, "Font")) ?? new Map<string, PdfValue>();
  return sameEntries(fonts, before) ? now : withFonts(doc, now, resources, fonts);
}
