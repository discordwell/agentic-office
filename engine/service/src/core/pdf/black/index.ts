// Blacking out: what a page draws under boxes is taken out of the file and black drawn in its place, and so is every
// copy of its words that the file has besides. The file is written whole and read again, and is given back only once that
// reading finds nothing of what went: no letter, no drawing and no pixel under the black, and none of the words in any
// string of the file. Whatever cannot be shown to be gone refuses all of it, with where it is.
import { PDF_OPEN_LIMITS, type EngineDoc, type PdfEngine } from "@agentic-office/contracts";
import type { ObjRef, Rect } from "@agentic-office/types";
import { num } from "../fill/appearance.ts";
import { wholeOf } from "../notes/history.ts";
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
  pdfStream,
  PDF_NULL,
  refOf,
  arrayOf,
  withKey,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { catalogOf, pageTree, resolve, terminalFields, type PdfModel } from "../read/index.ts";
import { contentStreams, displaySize, toDisplayPoint, type PageNode } from "../read/pages.ts";
import { balanceOf } from "../stamp/walk.ts";
import { at, numbers, textAt } from "../read/values.ts";
import { unsaidMarks } from "../words/edits.ts";
import { sameOutside } from "../words/shown.ts";
import { thinned } from "../words/rewrite.ts";
import { pageWritten } from "../words/write.ts";
import { copiesOut, Edited, listLess, stillSaid, type Copy } from "./copies.ts";
import { blackened, isBlack } from "./pictures.ts";
import { meets, underOn, type Area, type Kept, type Origin } from "./take.ts";
import { Telling } from "./telling.ts";

export { wordsAt, type Spot } from "./find.ts";
export type { Copy } from "./copies.ts";
export { Telling } from "./telling.ts";

export interface BlackAsk {
  /** The boxes of each page to black out, by its place from 0, as the page is shown. */
  readonly areas: ReadonlyMap<number, readonly Rect[]>;
  /** Those of them that were asked for as boxes: what stands under them is known by reading it. */
  readonly boxed: ReadonlyMap<number, readonly Rect[]>;
  /** Words asked for by what they say, which are to be gone wherever the file has them. */
  readonly words: readonly string[];
  /** Words asked for on some pages alone, which go from the file's properties and the like besides. */
  readonly onPages: readonly string[];
}
export type BlackRefusal =
  | (Kept & { readonly page: number })
  /** A picture that cannot be taken apart. */
  | { readonly why: "packed"; readonly page: number }
  /** The file still says the words, under this key of it. */
  | { readonly why: "said"; readonly key: string }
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
      /** Other fields and marks say the words too. */
      readonly elsewhere: boolean;
    }
  | { readonly ok: false; readonly refused: readonly BlackRefusal[] };

const OPEN_MS = PDF_OPEN_LIMITS.openMs;
/** The stream that draws the black is known by this key of its dictionary. */
const OURS = "AOBlack";
const isOurs = (doc: ObjectDoc, ref: ObjRef): boolean => dictOf(doc.get(ref))?.has(OURS) === true;
/** The boxes that ao blacked out on a page, as it is shown. */
export function blackDrawn(doc: ObjectDoc, node: PageNode): Rect[] {
  return contentStreams(doc, node).filter((r) => isOurs(doc, r)).flatMap((ref) => {
    const data = doc.decoded(ref);
    const text = data instanceof Uint8Array ? new TextDecoder("latin1").decode(data) : "";
    return [...text.matchAll(/(-?[\d.]+) (-?[\d.]+) (-?[\d.]+) (-?[\d.]+) re/gu)].map((m) => {
      const [x = 0, y = 0, w = 0, h = 0] = m.slice(1).map(Number);
      return boxOn(node, [x, y, x + w, y + h]);
    });
  });
}

/** A page without the black drawn on it, and the opening of what stands under it. */
const without = (doc: ObjectDoc, node: PageNode): PageNode => ({
  ...node,
  dict: new Map([...node.dict, ["Contents", pdfArray(contentStreams(doc, node).filter((r) => !isOurs(doc, r)).map(pdfRef))]]),
});

const boxOn = (node: PageNode, [x0, y0, x1, y1]: Area): Rect => {
  const [p, q] = [toDisplayPoint(node, x0, y0), toDisplayPoint(node, x1, y1)];
  return { x0: Math.min(p.x, q.x), x1: Math.max(p.x, q.x), top: Math.min(p.y, q.y), bottom: Math.max(p.y, q.y) };
};

/** What a page loses besides what stands under the boxes: places in which its drawing may be another one. */
interface Taken {
  readonly more: readonly Rect[];
}

/**
 * The file with the content of each of these pages in one stream. A program may cut a page's content anywhere, also
 * between an operator and what it is given, and then neither part alone says what is drawn.
 */
async function joined(doc: ObjectDoc, pages: Iterable<number>): Promise<ObjectDoc> {
  const nodes = pageTree(doc);
  const changes: ObjectChange[] = [];
  for (const index of pages) {
    const node = nodes[index];
    const parts = node === undefined ? [] : contentStreams(doc, node).map((r) => doc.decoded(r));
    if (node === undefined || parts.length < 2 || !parts.every((p) => p instanceof Uint8Array)) continue;
    const text = new Uint8Array(parts.reduce((n, p) => n + p.length + 1, 0)).fill(0x0a);
    let at = 0;
    for (const p of parts) {
      text.set(p, at);
      at += p.length + 1;
    }
    const ref = newRef(doc, changes.filter((c) => c.ref === "new").length);
    changes.push({ ref: "new", value: pdfStream([], text), why: "stamp" }, { ref: node.ref, value: withKey({ t: "dict", v: node.dict }, "Contents", pdfRef(ref)), why: "stamp" });
  }
  const r = changes.length === 0 ? null : await openObjects(doc.append(changes).bytes);
  return r?.ok === true ? r.doc : doc;
}

export async function blackOut(given: ObjectDoc, model: PdfModel, engine: PdfEngine, ask: BlackAsk): Promise<BlackOut> {
  const doc = await joined(given, ask.areas.keys());
  const nodes = pageTree(doc);
  const e = new Edited(doc);
  const news: PdfValue[] = [];
  const add = (value: PdfValue): PdfValue => pdfRef(newRef(doc, news.push(value) - 1));
  const refused: BlackRefusal[] = [];
  const taken = new Map<number, Taken>();
  const gone = new Set<ObjRef>();
  // What the fields and marks say that go.
  const held: string[] = [];
  const areasOf = (index: number): Area[] => {
    const page = model.pages[index];
    return page === undefined ? [] : (ask.areas.get(index) ?? []).map((r) => userBox(page, r));
  };
  const said = new Telling(ask.words);
  const read = await lettersUnder(doc, engine, nodes, ask);
  for (const [index, node] of nodes.entries()) {
    const areas = areasOf(index);
    const annots = (arrayOf(resolve(doc, node.dict.get("Annots"))) ?? []).flatMap((a) => refOf(a) ?? []);
    const out = annots.filter((ref) => underMark(doc, ref, areas) || (ask.words.length > 0 && tellsMark(doc, ref, said)));
    held.push(...out.flatMap((ref) => heldBy(doc, ref)));
    // An attached file goes with its mark: nobody can look into it for a copy.
    for (const ref of [...out, ...annots.filter((r) => nameOf(dictOf(doc.get(r))?.get("Subtype")) === "FileAttachment")]) gone.add(ref);
    if (areas.length === 0) continue;
    const under = underOn(doc, node, areas, read.origins.get(index));
    refused.push(...under.kept.map((k) => ({ ...k, page: index })));
    const pictures = [];
    for (const drawn of under.images) {
      const now = await blackened(doc, drawn, areas, engine, add);
      if (now.ok) pictures.push({ drawn, by: add(now.value) });
      else refused.push({ why: "packed", page: index });
    }
    if (refused.length > 0) continue;
    const shows = [...under.letters].map(([show, cut_]) => ({ show, moves: show.glyphs.map((_, k) => (cut_.has(k) ? null : 0)), puts: [] }));
    const { splices } = unsaidMarks(doc, { node, marks: under.marks }, shows);
    const cut = [...under.letters].map(([show, cut_]) => ({ in: show.in, at: show.at, end: show.end, text: thinned(show, cut_) }));
    const page = pageWritten(doc, node, { shows: [], splices: [...splices, ...cut, ...under.splices], pictures }, (v) => refOf(add(v)) as ObjRef);
    e.set(node.ref, blackOn(doc, node, page, areas, add));
    taken.set(index, {
      more: under.more.map((a) => boxOn(node, a)),
    });
  }
  if (refused.length > 0) return { ok: false, refused };
  const tells = new Telling([...ask.words, ...ask.onPages], runsOf([...read.texts, ...held]));
  const marks = marksOut(e, nodes, gone, ask.words.length > 0 ? said : null);
  const copies = copiesOut(e, tells);
  if ([...gone].some((r) => nameOf(dictOf(doc.get(r))?.get("Subtype")) === "FileAttachment")) copies.add("attached");
  const changes = [...[...e.now].map(([ref, value]) => ({ ref, value, why: "stamp" as const })), ...news.map((value) => ({ ref: "new" as const, value, why: "stamp" as const }))];
  const opened = await openObjects(doc.append(changes).bytes);
  const bytes = opened.ok ? await wholeOf(opened.doc) : null;
  const again = bytes === null ? null : await openObjects(bytes);
  if (bytes === null || again?.ok !== true) return { ok: false, refused: [{ why: "shown", page: 0, by: "file" }] };
  const proof = await proven({ was: doc, now: again.doc, model, engine, ask, areasOf, taken, gone, tells });
  return proof.refused.length > 0 ? { ok: false, refused: proof.refused } : { ok: true, bytes, doc: again.doc, copies, marks, elsewhere: proof.elsewhere };
}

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

/** What a mark says, or a field holds. */
function heldBy(doc: ObjectDoc, ref: ObjRef): string[] {
  const parent = refOf(dictOf(doc.get(ref))?.get("Parent"));
  return [ref, ...(parent === null ? [] : [parent])].flatMap((r) => ["V", "Contents"].flatMap((k) => textAt(doc, doc.get(r), k) ?? []));
}

/** Whether a mark or a link says the words. */
function tellsMark(doc: ObjectDoc, ref: ObjRef, said: Telling): boolean {
  const d = dictOf(doc.get(ref));
  if (d === null || nameOf(d.get("Subtype")) === "Widget") return false;
  const action = dictOf(resolve(doc, d.get("A")));
  return ["Contents", "RC", "Subj"].some((k) => said.by(textAt(doc, doc.get(ref), k) ?? "")) || (action !== null && [...action].some(([k]) => said.by(decodeURI_(textAt(doc, { t: "dict", v: action }, k) ?? ""))));
}
const decodeURI_ = (s: string): string => {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
};

/** Takes marks and fields out, with what goes with them; `said`: words that no other field or mark may say either. */
function marksOut(e: Edited, nodes: readonly PageNode[], gone: Set<ObjRef>, said: Telling | null): boolean {
  const { doc } = e;
  let any = gone.size > 0;
  const all = nodes.map((n) => (arrayOf(resolve(doc, n.dict.get("Annots"))) ?? []).flatMap((a) => refOf(a) ?? []));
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
    const holds = said !== null && ["V", "DV", "RV", "TU"].some((k) => said.by(textAt(doc, doc.get(f.ref), k) ?? ""));
    if (out.length === 0 && !holds) continue;
    any = true;
    // What it holds is what stood under the black: no other place of it shows it either.
    emptied(f.ref);
    if (holds) e.entries(f.ref, { TU: null });
    for (const w of f.widgets.filter((x) => !gone.has(x))) {
      emptied(w);
      const states = dictOf(resolve(doc, dictOf(resolve(doc, dictOf(doc.get(w))?.get("AP")))?.get("N")));
      const isBox = states !== null && dictOf(doc.get(w))?.has("AS") === true;
      if (isBox) e.entries(w, { AS: pdfName("Off") });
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
  return any;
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

interface Written {
  readonly was: ObjectDoc;
  readonly now: ObjectDoc;
  readonly model: PdfModel;
  readonly engine: PdfEngine;
  readonly ask: BlackAsk;
  readonly areasOf: (index: number) => Area[];
  readonly taken: ReadonlyMap<number, Taken>;
  /** The marks and fields that went, on whatever page. */
  readonly gone: ReadonlySet<ObjRef>;
  readonly tells: Telling;
}

/** What the written file, read anew, still has of what went, or shows otherwise than it should. */
async function proven({ was, now, model, engine, ask, areasOf, taken, gone, tells }: Written): Promise<{ readonly refused: BlackRefusal[]; readonly elsewhere: boolean }> {
  const refused: BlackRefusal[] = [];
  const nodes = pageTree(now);
  const [before, after] = [await engine.open(was.plain, OPEN_MS), await engine.open(now.plain, OPEN_MS)];
  if ("refused" in before || "refused" in after) return { refused: [{ why: "shown", page: 0, by: "file" }], elsewhere: false };
  try {
    for (const [index, { more }] of taken) {
      const [node, page, areas, boxes] = [nodes[index], model.pages[index], areasOf(index), ask.areas.get(index) ?? []];
      if (node === undefined || page === undefined) return { refused: [{ why: "shown", page: index, by: "file" }], elsewhere: false };
      const left = underOn(now, without(now, node), areas);
      if (left.letters.size + left.splices.length + left.kept.length > 0) refused.push({ why: "shown", page: index, by: "left" });
      for (const i of left.images) if (!(await isBlack(now, i, areas, engine))) refused.push({ why: "packed", page: index });
      if ((await after.chars(index)).some((c) => c.ch.trim() !== "" && c.obj >= 0 && boxes.some((b) => inside(c, b)))) refused.push({ why: "shown", page: index, by: "letters" });
      const { w, h } = displaySize(node);
      const marks = [...gone].flatMap((r) => markBox(was, node, r));
      const seen = [...boxes, ...more, ...marks].map((r) => ({ x0: Math.max(0, r.x0 - 1), top: Math.max(0, r.top - 1), x1: Math.min(w, r.x1 + 1), bottom: Math.min(h, r.bottom + 1) }));
      if (!(await sameOutside(before, after, page, index, seen, [], true))) refused.push({ why: "shown", page: index, by: "drawing" });
    }
  } finally {
    before.close();
    after.close();
  }
  if (now.revisions.length !== 1) refused.push({ why: "shown", page: 0, by: "file" });
  const said = stillSaid(now, tells, new Set(nodes.flatMap((n) => contentStreams(now, n))));
  const words = ask.words.length > 0 ? stillSaid(now, new Telling(ask.words), new Set(nodes.flatMap((n) => contentStreams(now, n)))) : [];
  const still = [...said.filter((s) => s.on === "other"), ...words][0];
  if (still !== undefined) refused.push({ why: "said", key: still.key });
  return { refused, elsewhere: said.some((s) => s.on === "field" || s.on === "mark") };
}
