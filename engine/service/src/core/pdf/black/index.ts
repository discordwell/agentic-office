// Blacking out: what a page draws under boxes is taken out of the file and black drawn in its place, and so is every
// copy of its words that the file has besides. The file is written whole and read again, and is given back only once that
// reading finds nothing of what went: no letter, no drawing and no pixel under the black, and none of the words in any
// string of the file. Whatever cannot be shown to be gone refuses all of it, with where it is.
import { PDF_OPEN_LIMITS, type EngineDoc, type PdfEngine } from "@agentic-office/contracts";
import { digest } from "@agentic-office/crypto/keyless";
import type { ObjRef, Rect } from "@agentic-office/types";
import { num } from "../fill/appearance.ts";
import { reachable, wholeOf } from "../notes/history.ts";
import { userBox } from "../notes/space.ts";
import {
  dictOf,
  nameOf,
  newRef,
  openObjects,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStr,
  pdfStream,
  PDF_NULL,
  refOf,
  refParts,
  arrayOf,
  withKey,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { catalogOf, pageTree, resolve, terminalFields, type PdfModel } from "../read/index.ts";
import { contentStreams, displaySize, toDisplayPoint, type PageNode } from "../read/pages.ts";
import { balanceOf } from "../stamp/walk.ts";
import { at, numbers, textAt, textString } from "../read/values.ts";
import { sameOutside } from "../words/shown.ts";
import { thinned } from "../words/rewrite.ts";
import { pageWritten } from "../words/write.ts";
import { copiesOut, Edited, listLess, saidIn, stillDrawn, stillSaid, type Copy } from "./copies.ts";
import { blackened, isBlack } from "./pictures.ts";
import { prepared } from "./prepare.ts";
import { elementsQuieted, marksOwn, partOf, quieted, stillLoud } from "./quiet.ts";
import { wordsLeft } from "./last.ts";
import { lookSays, refsIn } from "./said.ts";
import { meets, underOn, type Area, type Kept, type Origin, type Under } from "./take.ts";
import { Telling, wordsOf } from "./telling.ts";
import { lettersOfFace, unusedOut } from "./unused.ts";

export { wordsAt, wordsOver, type Spot } from "./find.ts";
export { lettered, type Lettered } from "./letters.ts";
export type { Copy } from "./copies.ts";
export { userBox } from "../notes/space.ts";
export { wordsLeft } from "./last.ts";
export { lookSays } from "./said.ts";
export { ENDED, othersIn, Telling, wordsOf, type How, type Place } from "./telling.ts";

export interface BlackAsk {
  /** The boxes of each page to black out, by its place from 0, as the page is shown. */
  readonly areas: ReadonlyMap<number, readonly Rect[]>;
  /** Those of them that were asked for as boxes: what stands under them is known by reading it. */
  readonly boxed: ReadonlyMap<number, readonly Rect[]>;
  /** Words asked for by what they say, which are to be gone wherever the file has them. */
  readonly words: readonly string[];
  /** Words asked for on some pages alone, by the page's place from 0, which go from the file's properties and the like besides. */
  readonly onPages: ReadonlyMap<number, readonly string[]>;
}
export type BlackRefusal =
  | (Kept & { readonly page: number })
  /** A picture that cannot be taken apart. */
  | { readonly why: "packed"; readonly page: number }
  /** The file still says the words, under this key of it; `page`: the first that shows it or is made with it. */
  | { readonly why: "said"; readonly key: string; readonly page: number | null }
  /** What was written does not show what it should: something is left, a letter is, or the page is drawn otherwise beside the black. */
  | { readonly why: "shown"; readonly page: number; readonly by: "file" | "left" | "letters" | "drawing" };
export type BlackOut =
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly doc: ObjectDoc;
      /** What went besides what the pages print. */
      readonly copies: ReadonlySet<Copy>;
      /** Fields and marks went, or what they held. */
      readonly marks: boolean;
      /** The pages that are otherwise now, by their place from 0: black, or without a mark. */
      readonly pages: ReadonlySet<number>;
      /** In how many places the fields and marks of a page, by its place from 0, had words that went spelt otherwise than they were asked for. */
      readonly otherwise: ReadonlyMap<number, number>;
      /** Other fields and marks say the words too. */
      readonly elsewhere: boolean;
      /** The numbers that a typeface gives its letters spell some of it. */
      readonly numbered: boolean;
      /** A picture that is black in part is drawn whole at another place. */
      readonly pictures: boolean;
    }
  | { readonly ok: false; readonly refused: readonly BlackRefusal[] };

const OPEN_MS = PDF_OPEN_LIMITS.openMs;
/** The stream that draws the black is known by this key of its dictionary. */
const OURS = "AOBlack";
/** The file lists under this key what went black where no page shows it: marks and fields by their numbers, properties by their names. */
const WENT = "AOBlacked";
const isOurs = (doc: ObjectDoc, ref: ObjRef): boolean => dictOf(doc.get(ref))?.has(OURS) === true;
/** The boxes that ao blacked out on a page, as it is shown. */
export const blackDrawn = (doc: ObjectDoc, node: PageNode): Rect[] => blackAreas(doc, node).map((a) => boxOn(node, a));

/** Those boxes in the page's own measure, which is the same however the page is turned. */
export function blackAreas(doc: ObjectDoc, node: PageNode): Area[] {
  return contentStreams(doc, node).filter((r) => isOurs(doc, r)).flatMap((ref) => {
    const data = doc.decoded(ref);
    const text = data instanceof Uint8Array ? new TextDecoder("latin1").decode(data) : "";
    return [...text.matchAll(/(-?[\d.]+) (-?[\d.]+) (-?[\d.]+) (-?[\d.]+) re/gu)].map((m) => {
      const [x = 0, y = 0, w = 0, h = 0] = m.slice(1).map(Number);
      return [x, y, x + w, y + h] as const;
    });
  });
}

/**
 * The words that another state of the file has where this one is black, by the place of its pages from 0: whole words,
 * those that stand together as one text, and with them those of each line and each box alone where these are several. So a
 * black box tells what may not come back, and holds nothing of it itself. `bare`: the places where it has none.
 */
export async function wordsUnder(doc: ObjectDoc, engine: PdfEngine, areas: ReadonlyMap<number, readonly Area[]>): Promise<{ readonly words: readonly string[]; readonly bare: ReadonlyMap<number, readonly Area[]> }> {
  const nodes = pageTree(doc);
  const opened = areas.size === 0 ? null : await engine.open(doc.plain, OPEN_MS);
  if (opened === null || "refused" in opened) return { words: [], bare: areas };
  try {
    const [texts, bare]: [string[], Map<number, Area[]>] = [[], new Map()];
    for (const [index, at] of areas) {
      const node = nodes[index];
      if (node === undefined) continue;
      const boxes = at.map((a) => boxOn(node, a));
      const chars = await opened.chars(index);
      // The box each letter stands under, and the rest of its word with it.
      const under = chars.map((c) => boxes.findIndex((b) => inside(c, b)));
      const goesOn = (i: number): boolean => /[\p{L}\p{N}]/u.test(chars[i]?.ch ?? "");
      for (const step of [1, -1]) for (let i = step > 0 ? 1 : chars.length - 2; i >= 0 && i < chars.length; i += step) if (under[i] === -1 && goesOn(i) && goesOn(i - step)) under[i] = under[i - step] ?? -1;
      const blank = (c: Char): boolean => c.ch.trim() === "";
      bare.set(index, at.filter((_, k) => !chars.some((c) => !blank(c) && inside(c, boxes[k] as Rect))));
      texts.push(...runsOf([chars.map((c, i) => (blank(c) ? " " : under[i] === -1 ? "\n" : c.ch)).join("")]));
      let last = -1;
      const apart = chars.map((c, i) => {
        if (blank(c)) return /[\r\n]/u.test(c.ch) ? "\n" : " ";
        const was = last;
        last = under[i] ?? -1;
        return last === -1 ? "\n" : last === was ? c.ch : `\n${c.ch}`;
      });
      texts.push(...runsOf([apart.join("")]).filter((r) => wordsOf(r).length > 1));
    }
    return { words: [...new Set(texts.map((r) => r.trim()))], bare };
  } finally {
    opened.close();
  }
}

/** The pictures that a page draws, itself or in a form, each known by its bytes. */
export function picturesOf(doc: ObjectDoc, node: PageNode): Set<string> {
  const [out, seen] = [new Set<string>(), new Set<ObjRef>()];
  const walk = (v: PdfValue | null | undefined): void => {
    const ref = refOf(v);
    if (ref !== null && seen.has(ref)) return;
    if (ref !== null) seen.add(ref);
    const x = resolve(doc, v);
    if (x?.t === "stream" && nameOf(x.v.dict.get("Subtype")) === "Image") out.add(digest("sha256", x.v.raw));
    else if (x?.t === "array") x.v.forEach(walk);
    else for (const [k, y] of dictOf(x) ?? []) if (k !== "Parent" && k !== "P") walk(y);
  };
  walk(node.resources);
  return out;
}

/** Whether the file says the words anywhere besides what its pages print: in its properties, a bookmark, a field, a mark. */
export function saidBesides(doc: ObjectDoc, words: string): boolean {
  const said = new Telling([words]);
  return stillSaid(doc, said, new Set(pageTree(doc).flatMap((n) => contentStreams(doc, n)))).length + stillDrawn(doc, said).length > 0;
}

/** Whether a page is made with an object: what it draws, a mark or a field on it, or a part of these. */
function isMadeWith(doc: ObjectDoc, node: PageNode, sought: ObjRef | null): boolean {
  const seen = new Set<ObjRef>([node.ref]);
  const next: PdfValue[] = [{ t: "dict", v: node.dict }, ...(node.resources === null ? [] : [node.resources])];
  for (let v = next.pop(); v !== undefined; v = next.pop()) {
    if (v.t === "ref") {
      if (v.v === sought) return true;
      const to = doc.get(v.v);
      // Other pages are their own.
      if (to !== null && !seen.has(v.v) && nameOf(dictOf(to)?.get("Type")) !== "Page") next.push(to);
      seen.add(v.v);
    } else if (v.t === "array") next.push(...v.v);
    else for (const [k, x] of dictOf(v) ?? []) if (k !== "Parent" && k !== "P") next.push(x);
  }
  return sought === node.ref;
}

/** A page without the black drawn on it, and the opening of what stands under it. */
const without = (doc: ObjectDoc, node: PageNode): PageNode => ({
  ...node,
  dict: new Map([...node.dict, ["Contents", pdfArray(contentStreams(doc, node).filter((r) => !isOurs(doc, r)).map(pdfRef))]]),
});

/** A box in the page's own measure, as the page is shown. */
export const boxOn = (node: PageNode, [x0, y0, x1, y1]: Area): Rect => {
  const [p, q] = [toDisplayPoint(node, x0, y0), toDisplayPoint(node, x1, y1)];
  return { x0: Math.min(p.x, q.x), x1: Math.max(p.x, q.x), top: Math.min(p.y, q.y), bottom: Math.max(p.y, q.y) };
};

/** What a page loses besides what stands under the boxes: places in which its drawing may be another one. */
interface Taken {
  readonly more: readonly Rect[];
}

export async function blackOut(given: ObjectDoc, model: PdfModel, engine: PdfEngine, ask: BlackAsk): Promise<BlackOut> {
  const doc = await prepared(given);
  const nodes = pageTree(doc);
  const e = new Edited(doc);
  const news: PdfValue[] = [];
  const add = (value: PdfValue): PdfValue => pdfRef(newRef(doc, news.push(value) - 1));
  const refused: BlackRefusal[] = [];
  const areasOf = (index: number): Area[] => {
    const page = model.pages[index];
    return page === undefined ? [] : (ask.areas.get(index) ?? []).map((r) => userBox(page, r));
  };
  const said = new Telling(ask.words);
  const saidOn = (index: number): Telling => (ask.onPages.has(index) ? new Telling([...ask.words, ...(ask.onPages.get(index) ?? [])]) : said);
  const read = await lettersUnder(doc, engine, nodes, ask);
  // The marks and fields that go, and what they hold.
  const [gone, held]: [Set<ObjRef>, string[]] = [new Set(), []];
  for (const [index, node] of nodes.entries()) {
    const areas = areasOf(index);
    const here = saidOn(index);
    const annots = annotsOf(doc, node);
    const out = annots.filter((ref) => underMark(doc, ref, areas) || (here.any && tellsMark(doc, ref, here)));
    held.push(...out.flatMap((ref) => heldBy(doc, ref)));
    // An attached file goes with its mark: nobody can look into it for a copy.
    for (const ref of [...out, ...annots.filter((r) => nameOf(dictOf(doc.get(r))?.get("Subtype")) === "FileAttachment")]) gone.add(ref);
  }
  const tells = new Telling([...ask.words, ...[...ask.onPages.values()].flat()], runsOf([...read.texts, ...held]));
  const taken = new Map<number, Taken>();
  // What the file's structure knows the parts of the content by that lose something, the typefaces with a drawing for
  // each letter that lose letters, and the pictures that are painted over.
  const [parts, faces, tables, painted] = [new Set<string>(), new Set<ObjRef>(), new Set<ObjRef>(), new Set<ObjRef>()];
  for (const [index, node] of nodes.entries()) {
    const areas = areasOf(index);
    if (areas.length === 0 && !marksOwn(doc, node)) continue;
    const under = underOn(doc, node, areas, read.origins.get(index));
    if (areas.length > 0) refused.push(...under.kept.map((k) => ({ ...k, page: index })));
    const pictures = [];
    for (const drawn of under.images) {
      const now = await blackened(doc, drawn, areas, engine, add);
      if (now.ok) pictures.push({ drawn, by: add(now.value) });
      else refused.push({ why: "packed", page: index });
      if (drawn.ref !== null) painted.add(drawn.ref);
    }
    if (refused.length > 0) continue;
    for (const m of under.holding) for (const part of [partOf(doc, node, m)]) if (part !== null) parts.add(part);
    for (const show of under.letters.keys()) for (const ref of [refOf(show.state.font?.entry)]) if (ref !== null) (nameOf(at(doc, doc.get(ref), "Subtype")) === "Type3" ? faces : tables).add(ref);
    const cut = [...under.letters].map(([show, out]) => ({ in: show.in, at: show.at, end: show.end, text: thinned(show, out) }));
    const splices = [...quieted(doc, under, (t) => tells.by(t)), ...cut, ...under.splices];
    if (areas.length === 0 && splices.length === 0) continue;
    const page = pageWritten(doc, node, { shows: [], splices, pictures }, (v) => refOf(add(v)) as ObjRef);
    e.set(node.ref, areas.length === 0 ? page : blackOn(doc, node, page, areas, add));
    if (areas.length > 0) taken.set(index, { more: under.more.map((a) => boxOn(node, a)) });
  }
  if (refused.length > 0) return { ok: false, refused };
  const marks = marksOut(e, nodes, gone, ask.words.length > 0 ? said : null);
  const copies = copiesOut(e, tells);
  if (elementsQuieted(e, parts, gone)) copies.add("read_aloud");
  if ([...gone].some((r) => nameOf(dictOf(doc.get(r))?.get("Subtype")) === "FileAttachment")) copies.add("attached");
  noted(e, marks, tells);
  const changes = [...[...e.now].map(([ref, value]) => ({ ref, value, why: "stamp" as const })), ...news.map((value) => ({ ref: "new" as const, value, why: "stamp" as const }))];
  const opened = await openObjects(doc.append(changes).bytes);
  const bytes = opened.ok ? await wholeOf(await unusedOut(opened.doc, faces, tables)) : null;
  const again = bytes === null ? null : await openObjects(bytes);
  if (bytes === null || again?.ok !== true) return { ok: false, refused: [{ why: "shown", page: 0, by: "file" }] };
  const proof = await proven({ was: doc, now: again.doc, model, engine, ask, areasOf, taken, marks, tells });
  if (proof.refused.length > 0) return { ok: false, refused: proof.refused };
  // A picture that is drawn at another place too is whole there.
  const left = painted.size === 0 ? null : reachable(again.doc);
  // Whoever takes a typeface apart finds its letters in the order in which many programs number them, that of their first use.
  const numbered = [...tables].some((face) => tells.drawn([...lettersOfFace(doc, face)].sort(([a], [b]) => a - b).map(([, t]) => t).join("")));
  const pages = new Set([...ask.areas.keys(), ...taken.keys(), ...nodes.flatMap((n, i) => (annotsOf(doc, n).some((r) => marks.has(r)) ? [i] : []))]);
  const otherwise = new Map([...nodes.entries()].map(([i, n]) => [i, otherwiseOn(e, annotsOf(doc, n), marks, saidOn(i))] as const).filter(([, n]) => n > 0));
  return { ok: true, bytes, doc: again.doc, pages, numbered, otherwise, copies, marks: marks.size > 0, elsewhere: proof.elsewhere, pictures: [...painted].some((r) => left?.has(r) === true) };
}

/** What a mark is known by in another state of the file, beside its number: its own name, which is not to be read here. */
export const markSign = (name: string): string => digest("sha256", new TextEncoder().encode(name)).slice(-12);

/** A name that a program drew by lot, which nobody can guess: any other may be one of the words, or be made of them, as UUIDs of the versions 3 and 5 are. */
const DRAWN = /^ao-[\da-z]{16}|[\da-f]{8}-[\da-f]{4}-[^35][\da-f]{3}-[\da-f]{4}-[\da-f]{12}/iu;
/** The properties that a person sees, by which an older copy is known to have them. */
const SEEN: ReadonlySet<string> = new Set(["Title", "Author", "Subject", "Keywords"]);

/**
 * Lists what went, so that an older copy of the file can be told not to bring it back. It says nothing of what that said,
 * and nothing in it is made from that, as whoever has the file could try out what gives the same.
 */
function noted(e: Edited, marks: ReadonlySet<ObjRef>, tells: Telling): void {
  const { doc } = e;
  const [root, info] = ["Root", "Info"].map((k) => refOf(dictOf(doc.trailer)?.get(k)));
  const left = info == null ? [] : [...(dictOf(doc.get(info)) ?? new Map<string, PdfValue>()).keys()];
  const properties = left.filter((k) => SEEN.has(k) && e.dict(info as ObjRef)?.has(k) !== true);
  const names = [...marks].flatMap((ref) => textAt(doc, doc.get(ref), "NM") ?? []).filter((name) => DRAWN.test(name) && !tells.by(name));
  const now = [...[...marks].map((ref) => pdfNum(refParts(ref).num)), ...[...names.map(markSign), ...properties].map((t) => pdfStr(latin1Bytes(t)))];
  const had = arrayOf(resolve(doc, dictOf(catalogOf(doc))?.get(WENT))) ?? [];
  if (root != null && now.length > 0) e.entries(root, { [WENT]: pdfArray([...had, ...now]) });
}

/** What a file lists as gone black: numbers of marks and fields, the signs of marks, names of properties. */
export function wentBlack(doc: ObjectDoc): ReadonlySet<number | string> {
  return new Set((arrayOf(resolve(doc, dictOf(catalogOf(doc))?.get(WENT))) ?? []).flatMap((v): (number | string)[] => (v.t === "num" ? [v.v] : v.t === "str" ? [textString(v.v)] : [])));
}

const annotsOf = (doc: ObjectDoc, node: PageNode): ObjRef[] => refsIn(doc, node.dict.get("Annots")).flatMap((a) => refOf(a) ?? []);

/** The page with black over the areas, drawn after all it draws, with nothing that its content sets left standing. */
function blackOn(doc: ObjectDoc, node: PageNode, page: PdfValue, areas: readonly Area[], add: (v: PdfValue) => PdfValue): PdfValue {
  const { open } = balanceOf(contentStreams(doc, node).flatMap((r) => { const d = doc.decoded(r); return d instanceof Uint8Array ? [d] : []; }));
  const ours = (text: string): PdfValue => add(pdfStream([[OURS, { t: "bool", v: true }]], latin1Bytes(text)));
  const boxes = areas.map(([x0, y0, x1, y1]) => `${num(x0)} ${num(y0)} ${num(x1 - x0)} ${num(y1 - y0)} re`);
  const shut = open.toReversed().map((k) => (k === "q" ? "Q" : "EMC"));
  const contents = dictOf(page)?.get("Contents");
  const own = contents?.t === "ref" ? (arrayOf(doc.get(contents.v)) ?? [contents]) : (arrayOf(contents) ?? []);
  // Black through and through, whatever the content left set.
  const resources = dictOf(page)?.get("Resources") ?? node.resources;
  const states = dictOf(at(doc, resources, "ExtGState")) ?? new Map<string, PdfValue>();
  const plain = pdfDict([["ca", pdfNum(1)], ["CA", pdfNum(1)], ["BM", pdfName("Normal")], ["SMask", pdfName("None")], ["OP", { t: "bool", v: false }], ["op", { t: "bool", v: false }]]);
  const held = pdfDict([...new Map([...(dictOf(resolve(doc, resources)) ?? []), ["ExtGState", pdfDict([...new Map([...states, [OURS, plain]])])]])]);
  return withKey(withKey(page, "Resources", held), "Contents", pdfArray([ours("q"), ...own, ours(`${shut.join(" ")} Q q /${OURS} gs 0 g ${boxes.join(" ")} f Q`)]));
}

function markBox(doc: ObjectDoc, node: PageNode, ref: ObjRef): Rect[] {
  const r = numbers(doc, dictOf(doc.get(ref))?.get("Rect"));
  return r?.length === 4 ? [boxOn(node, [Math.min(r[0] ?? 0, r[2] ?? 0), Math.min(r[1] ?? 0, r[3] ?? 0), Math.max(r[0] ?? 0, r[2] ?? 0), Math.max(r[1] ?? 0, r[3] ?? 0)])] : [];
}

/** Whether a mark, a field or a link stands under an area. */
function underMark(doc: ObjectDoc, ref: ObjRef, areas: readonly Area[]): boolean {
  const mark = dictOf(doc.get(ref));
  // Some say where they are drawn beside their box, or have none.
  const ink = (arrayOf(resolve(doc, mark?.get("InkList"))) ?? []).flatMap((l) => numbers(doc, l) ?? []);
  const all = [...["Rect", "QuadPoints", "L", "Vertices", "CL"].map((k) => numbers(doc, mark?.get(k)) ?? []), ink].filter((n) => n.length >= 4);
  return all.some((n) => {
    const [xs, ys] = [n.filter((_, k) => k % 2 === 0), n.filter((_, k) => k % 2 === 1)];
    return areas.some((x) => meets(x, [Math.min(...xs), Math.min(...ys), Math.max(...xs) + 0.6, Math.max(...ys) + 0.6], 0.5));
  });
}

/** The texts of a value and of the values in it. */
const textsIn = (doc: ObjectDoc, v: PdfValue): string[] => {
  const s = resolve(doc, v);
  return s?.t === "str" ? [textString(s.v)] : s?.t === "array" ? s.v.flatMap((x) => textsIn(doc, x)) : [];
};

/** What a mark says, or a field holds. */
function heldBy(doc: ObjectDoc, ref: ObjRef): string[] {
  const parent = refOf(dictOf(doc.get(ref))?.get("Parent"));
  return [ref, ...(parent === null ? [] : [parent])].flatMap((r) => ["V", "Contents"].flatMap((k) => textAt(doc, doc.get(r), k) ?? []));
}

/** Whether a mark or a link says the words, in what it shows or in what a viewer keeps with it. */
export function tellsMark(doc: ObjectDoc, ref: ObjRef, said: Telling): boolean {
  // What a mark shows may be nowhere but in its drawing.
  const d = dictOf(doc.get(ref));
  if (d === null || nameOf(d.get("Subtype")) === "Widget") return false;
  const [action, attached] = [dictOf(resolve(doc, d.get("A"))), resolve(doc, d.get("FS"))];
  return (
    said.drawn(lookSays(doc, doc.get(ref))) ||
    ["Contents", "RC", "Subj"].some((k) => said.by(saidIn(textAt(doc, doc.get(ref), k) ?? ""))) ||
    (attached !== null && textsIn(doc, pdfArray([attached, ...(dictOf(attached)?.values() ?? [])])).some((t) => said.by(t))) ||
    (action !== null && [...action].some(([k]) => said.by(decodeURI_(textAt(doc, { t: "dict", v: action }, k) ?? ""))))
  );
}
const decodeURI_ = (s: string): string => {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
};

/**
 * In how many places the marks and fields of a page had words that went spelt otherwise than they were asked for. What
 * one says in several ways, as its text, its text with looks and its drawing, is one place.
 */
function otherwiseOn(e: Edited, annots: readonly ObjRef[], went: ReadonlySet<ObjRef>, said: Telling): number {
  const { doc } = e;
  if (!said.any) return 0;
  const count = (texts: readonly string[]): number => texts.reduce((n, t) => n + said.otherwise(t), 0);
  const most = (texts: readonly string[]): number => Math.max(0, ...texts.map((t) => said.otherwise(t.replace(/<[^>]*>/gu, ""))));
  const at = (ref: ObjRef, keys: readonly string[]): string[] => keys.flatMap((k) => textsIn(doc, dictOf(doc.get(ref))?.get(k) ?? PDF_NULL));
  const inDict = (v: PdfValue | undefined, keys?: readonly string[]): string[] => [...(dictOf(resolve(doc, v)) ?? [])].flatMap(([k, x]) => (keys?.includes(k) ?? true ? textsIn(doc, x) : []));
  const fields = terminalFields(doc).filter((f) => went.has(f.ref) && annots.includes(f.widgets[0] ?? f.ref));
  const ofFields = fields.map((f) => {
    const [had, has] = [arrayOf(resolve(doc, dictOf(doc.get(f.ref))?.get("Opt"))) ?? [], arrayOf(e.dict(f.ref)?.get("Opt")) ?? []];
    const choices = had.length === has.length ? [] : had;
    const captions = f.widgets.map((w) => most(inDict(dictOf(doc.get(w))?.get("MK"), ["CA", "RC", "AC"])));
    return most([...at(f.ref, ["V", "DV", "RV"]), ...f.widgets.map((w) => lookSays(doc, doc.get(w)))]) + count(at(f.ref, ["TU"])) + [...choices.map((o) => most(textsIn(doc, o))), ...captions].reduce((n, x) => n + x, 0);
  });
  const ofMarks = annots.filter((ref) => nameOf(dictOf(doc.get(ref))?.get("Subtype")) !== "Widget").map((ref) => {
    const author = went.has(ref) || e.dict(ref)?.has("T") !== true ? count(at(ref, ["T"])) : 0;
    if (!went.has(ref)) return author;
    const d = dictOf(doc.get(ref));
    return author + most([...at(ref, ["Contents", "RC"]), lookSays(doc, doc.get(ref))]) + count([...at(ref, ["Subj"]), ...inDict(d?.get("A")).map(decodeURI_)]) + most(inDict(d?.get("FS")));
  });
  return [...ofFields, ...ofMarks].reduce((n, x) => n + x, 0);
}

/**
 * Takes marks and fields out, with what goes with them; `said`: words that no other field or mark may say either.
 * Answers with those that show something else now.
 */
function marksOut(e: Edited, nodes: readonly PageNode[], gone: Set<ObjRef>, said: Telling | null): Set<ObjRef> {
  const { doc } = e;
  const other = new Set<ObjRef>();
  const all = nodes.map((n) => annotsOf(doc, n));
  // A popup goes with its mark, and an answer with what it answers.
  for (let n = -1; n !== gone.size;) {
    n = gone.size;
    for (const ref of all.flat()) {
      const d = dictOf(doc.get(ref));
      if ([d?.get("Parent"), d?.get("IRT")].some((x) => gone.has(refOf(x) ?? ("" as ObjRef))) && nameOf(d?.get("Subtype")) !== "Widget") gone.add(ref);
      const popup = refOf(d?.get("Popup"));
      if (gone.has(ref) && popup !== null) gone.add(popup);
    }
  }
  const emptied = (ref: ObjRef): void => e.entries(ref, { V: null, DV: null, RV: null, I: null });
  for (const f of terminalFields(doc)) {
    const out = f.widgets.filter((w) => gone.has(w));
    const holds = said !== null && (["V", "DV", "RV", "TU"].some((k) => said.by(saidIn(textAt(doc, doc.get(f.ref), k) ?? ""))) || f.widgets.some((w) => said.drawn(lookSays(doc, doc.get(w)))));
    const choices = said === null ? [] : (arrayOf(resolve(doc, dictOf(doc.get(f.ref))?.get("Opt"))) ?? []);
    const others = choices.filter((o) => !textsIn(doc, o).some((t) => said?.by(t) === true));
    if (others.length < choices.length) {
      other.add(f.ref);
      e.entries(f.ref, { Opt: pdfArray(others), I: null, TI: null });
    }
    if (out.length === 0 && !holds) continue;
    for (const w of [f.ref, ...f.widgets]) other.add(w);
    // What it holds is what stood under the black: no other place of it shows it either.
    emptied(f.ref);
    if (holds) e.entries(f.ref, { TU: null });
    for (const w of f.widgets.filter((x) => !gone.has(x))) {
      emptied(w);
      const states = dictOf(resolve(doc, dictOf(resolve(doc, dictOf(doc.get(w))?.get("AP")))?.get("N")));
      const isBox = states !== null && dictOf(doc.get(w))?.has("AS") === true;
      const shows = said?.drawn(lookSays(doc, doc.get(w))) === true;
      // A button's caption, in each of its states.
      const caption = dictOf(resolve(doc, dictOf(doc.get(w))?.get("MK")));
      if (said !== null && caption !== null && ["CA", "RC", "AC"].some((k) => said.by(textAt(doc, { t: "dict", v: caption }, k) ?? ""))) e.entries(w, { MK: pdfDict([...caption].filter(([k]) => !["CA", "RC", "AC"].includes(k))) });
      if (isBox && !shows) e.entries(w, { AS: pdfName("Off") });
      else e.entries(w, { AP: null });
    }
    if (f.ref !== f.widgets[0] || f.widgets.length > 1) e.entries(f.ref, { Kids: listLess(doc, dictOf(doc.get(f.ref))?.get("Kids"), gone) });
    if (out.length === f.widgets.length) gone.add(f.ref);
  }
  if (said !== null)
    for (const ref of all.flat()) if (!gone.has(ref) && said.by(textAt(doc, doc.get(ref), "T") ?? "") && nameOf(dictOf(doc.get(ref))?.get("Subtype")) !== "Widget") e.entries(ref, { T: null });
  for (const [i, node] of nodes.entries()) {
    if (!(all[i] ?? []).some((r) => gone.has(r))) continue;
    e.set(node.ref, withKey(e.now.get(node.ref) ?? { t: "dict", v: node.dict }, "Annots", listLess(doc, node.dict.get("Annots"), gone)));
  }
  // Fields that are gone are in no list of fields, and nothing stands where they were.
  const root = refOf(dictOf(doc.trailer)?.get("Root"));
  const catalog = dictOf(catalogOf(doc));
  const form = catalog?.get("AcroForm");
  const held = dictOf(resolve(doc, form));
  if (root !== null && held !== null && gone.size > 0) {
    const fields = { Fields: listLess(doc, held.get("Fields"), gone), ...(held.has("CO") ? { CO: listLess(doc, held.get("CO"), gone) } : {}) };
    const ref = refOf(form);
    if (ref !== null) e.entries(ref, fields);
    else e.entries(root, { AcroForm: pdfDict([...new Map([...held, ...Object.entries(fields)])]) });
  }
  for (const ref of gone) e.set(ref, PDF_NULL);
  return other.union(gone);
}

/** What PDFium reads under the areas: the words under those asked for as boxes, a run for each line, and where every letter begins. */
async function lettersUnder(doc: ObjectDoc, engine: PdfEngine, nodes: readonly PageNode[], { areas, boxed }: BlackAsk): Promise<{ readonly texts: string[]; readonly origins: ReadonlyMap<number, readonly Origin[]> }> {
  const texts: string[] = [];
  const origins = new Map<number, Origin[]>();
  const opened = areas.size === 0 ? null : await engine.open(doc.plain, OPEN_MS);
  if (opened === null || "refused" in opened) return { texts, origins };
  try {
    for (const [index, boxes] of areas) {
      const [chars, node] = [await opened.chars(index), nodes[index]];
      if (node === undefined) continue;
      const on = (c: Char, all: readonly Rect[]): boolean => all.some((b) => inside(c, b));
      const own = boxed.get(index);
      if (own !== undefined) texts.push(chars.map((c) => (on(c, own) ? c.ch : c.ch.trim() === "" ? " " : "\n")).join(""));
      const corner = userPointOf(node);
      origins.set(index, chars.filter((c) => c.obj >= 0 && c.ch.trim() !== "" && on(c, boxes)).map((c) => ({ ...corner(c.origin.x, c.origin.y), size: Math.max(1, c.size) })));
    }
    return { texts, origins };
  } finally {
    opened.close();
  }
}

/** Takes a place on a page as it is shown to where it is in user space. */
function userPointOf(node: PageNode): (x: number, y: number) => { readonly x: number; readonly y: number } {
  const [o, a, b] = [toDisplayPoint(node, 0, 0), toDisplayPoint(node, 1, 0), toDisplayPoint(node, 0, 1)];
  const [p, q, r, s] = [a.x - o.x, a.y - o.y, b.x - o.x, b.y - o.y];
  const det = p * s - q * r || 1;
  return (x, y) => ({ x: (s * (x - o.x) - r * (y - o.y)) / det, y: (p * (y - o.y) - q * (x - o.x)) / det });
}
const runsOf = (texts: readonly string[]): string[] => texts.flatMap((t) => t.split(/\s*[\n\u0000]+\s*/u)).filter((t) => t.trim() !== "");

type Char = Awaited<ReturnType<EngineDoc["chars"]>>[number];
/** The middle of a letter is in the box. */
const inside = (c: Char, b: Rect): boolean => {
  const [x, y] = [(c.rect.x0 + c.rect.x1) / 2, (c.rect.top + c.rect.bottom) / 2];
  return x > b.x0 && x < b.x1 && y > b.top && y < b.bottom;
};

/** Letters without those that are drawn again over themselves or a little beside, as a shadow is: PDFium gives these once as long as both lines are alike. */
const once = (all: readonly Char[]): Char[] => {
  const again = (o: Char, c: Char): boolean => {
    const [dx, dy] = [Math.abs(o.origin.x - c.origin.x), Math.abs(o.origin.y - c.origin.y)];
    return (dx < c.rect.x1 - c.rect.x0 && dy < c.size / 6) || (dx < c.size / 2 && dy > c.size / 20 && dy < c.size / 2);
  };
  return [...Map.groupBy(all, (c) => c.ch).values()].flatMap((same) => same.filter((c, k) => !same.slice(0, k).some((o) => again(o, c))));
};

interface Written {
  readonly was: ObjectDoc;
  readonly now: ObjectDoc;
  readonly model: PdfModel;
  readonly engine: PdfEngine;
  readonly ask: BlackAsk;
  readonly areasOf: (index: number) => Area[];
  readonly taken: ReadonlyMap<number, Taken>;
  /** The marks and fields that went, or show something else, on whatever page. */
  readonly marks: ReadonlySet<ObjRef>;
  readonly tells: Telling;
}

/** What the written file, read anew, still has of what went, or shows otherwise than it should. */
async function proven({ was, now, model, engine, ask, areasOf, taken, marks, tells }: Written): Promise<{ readonly refused: BlackRefusal[]; readonly elsewhere: boolean }> {
  const refused: BlackRefusal[] = [];
  const saying = new Map<number, Under["saying"]>();
  const nodes = pageTree(now);
  const [before, after] = [await engine.open(was.plain, OPEN_MS), await engine.open(now.plain, OPEN_MS)];
  if ("refused" in before || "refused" in after) return { refused: [{ why: "shown", page: 0, by: "file" }], elsewhere: false };
  try {
    for (const [index, { more }] of taken) {
      const [node, page, areas, boxes] = [nodes[index], model.pages[index], areasOf(index), ask.areas.get(index) ?? []];
      if (node === undefined || page === undefined) return { refused: [{ why: "shown", page: index, by: "file" }], elsewhere: false };
      const left = underOn(now, without(now, node), areas);
      saying.set(index, left.saying);
      if (left.letters.size + left.splices.length + left.kept.length > 0) refused.push({ why: "shown", page: index, by: "left" });
      for (const i of left.images) if (!(await isBlack(now, i, areas, engine))) refused.push({ why: "packed", page: index });
      const [had, has] = [await before.chars(index), await after.chars(index)].map((all) => all.filter((c) => c.ch.trim() !== "" && c.obj >= 0)) as [Char[], Char[]];
      // Signs are read otherwise by what stands beside them, as a hyphen at a line's end.
      const letter = (c: Char): boolean => /[\p{L}\p{M}\p{N}]/u.test(c.ch);
      const under = (c: Char): boolean => boxes.some((b) => inside(c, b));
      if (has.some(under)) refused.push({ why: "shown", page: index, by: "letters" });
      // A letter that went stands no more often beside the black than it did: else others went in its place.
      const count = (all: readonly Char[]): Map<string, number> => new Map([...Map.groupBy(all, (c) => c.ch)].map(([ch, cs]) => [ch, cs.length] as const));
      const [beside, stay] = [count(once(had.filter((c) => !under(c)))), count(once(has))];
      if (had.some((c) => letter(c) && under(c) && (stay.get(c.ch) ?? 0) > (beside.get(c.ch) ?? 0))) refused.push({ why: "letters", page: index });
      const { w, h } = displaySize(node);
      const seen = [...boxes, ...more, ...[...marks].flatMap((r) => markBox(was, node, r))].map((r) => ({ x0: Math.max(0, r.x0 - 1), top: Math.max(0, r.top - 1), x1: Math.min(w, r.x1 + 1), bottom: Math.min(h, r.bottom + 1) }));
      if (!(await sameOutside(before, after, page, index, seen, [], true))) refused.push({ why: "shown", page: index, by: "drawing" });
    }
  } finally {
    before.close();
    after.close();
  }
  if (now.revisions.length !== 1) refused.push({ why: "shown", page: 0, by: "file" });
  const marksOf = (node: PageNode, i: number): Under["saying"] => saying.get(i) ?? (marksOwn(now, node) ? underOn(now, without(now, node), []).saying : new Set());
  const loud = nodes.findIndex((node, i) => stillLoud(now, node, marksOf(node, i), (t) => tells.by(t)));
  if (loud >= 0) refused.push({ why: "shown", page: loud, by: "left" });
  const pages = new Set(nodes.flatMap((n) => contentStreams(now, n)));
  const said = new Telling(ask.words);
  const found = stillSaid(now, tells, pages);
  // A field is called by the names of all that it is a part of.
  const names = terminalFields(now).filter((f) => said.named(f.fullName)).map((f) => ({ key: "T", ref: f.ref }));
  const words = said.any ? [...names, ...stillSaid(now, said, pages), ...stillDrawn(now, said), ...wordsLeft(now, ask.words)] : [];
  const still = [...found.filter((s) => s.on === "other"), ...words][0];
  if (still !== undefined) {
    const page = still.ref === null ? -1 : nodes.findIndex((n) => isMadeWith(now, n, still.ref));
    refused.push({ why: "said", key: still.key, page: page < 0 ? null : page });
  }
  return { refused, elsewhere: found.some((s) => s.on === "field" || s.on === "mark") };
}
