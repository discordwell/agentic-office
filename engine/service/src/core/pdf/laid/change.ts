// A mark that is there, anybody's, changed as a caller asks: other words, another colour, another place or size, another
// page. What is not asked stays. A look is drawn anew only where it no longer shows what the mark is: a look is laid into
// its /Rect by every viewer, so a mark that only moves keeps the one it has.
import type { NoteModel } from "@agentic-office/contracts";
import type { Rect, Rgb } from "@agentic-office/types";
import { num } from "../fill/appearance.ts";
import { drawnLetters } from "../fill/letters.ts";
import { styleNamed } from "../fill/lend.ts";
import { parseDa } from "../form/index.ts";
import { ICON } from "../notes/place.ts";
import { markAppearance } from "../notes/marked.ts";
import { popupsOf } from "../notes/page-annots.ts";
import { iconRect, userBox, userPoint } from "../notes/space.ts";
import { turnedKeys } from "../notes/printed.ts";
import { arrayOf, dictOf, nameOf, numOf, pdfArray, pdfDict, pdfName, pdfNum, pdfRef, pdfStream, refOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import type { Style } from "../print/shelf.ts";
import { displaySize, toDisplayPoint } from "../read/pages.ts";
import { OURS, type PageModel } from "../read/index.ts";
import { numbers, resolve, textAt } from "../read/values.ts";
import { boxValue, daOf, dated, iconLook, looksAs, rgbValue, SIGN, text, TICKS, type Building, type LaidOp, type LaidStep } from "./build.ts";
import { EDGE, formOf, stampLook, tickLook, widthOf, wordsLook, wrapped, type Look } from "./looks.ts";

type Relay = LaidStep & { readonly note: Extract<LaidOp, { op: "relay" }> };
type Point = readonly [number, number];

const NO_ROTATE = 16;
const QUADS = { highlight: "highlight", underline: "underline", strikeout: "strikeout", squiggly: "squiggly" } as const;
const isQuads = (kind: NoteModel["kind"]): kind is keyof typeof QUADS => kind in QUADS;

/** Takes the user-space points of the page a mark is on to where they stand once it is moved. */
type Move = (p: Point) => Point;
function moveOf(from: PageModel, to: PageModel, was: Rect, now: Rect): Move {
  const [sx, sy] = [(now.x1 - now.x0) / (was.x1 - was.x0 || 1), (now.bottom - now.top) / (was.bottom - was.top || 1)];
  return ([x, y]) => {
    const d = toDisplayPoint(from, x, y);
    return userPoint(to, now.x0 + (d.x - was.x0) * sx, now.top + (d.y - was.top) * sy);
  };
}

/** Numbers in pairs, each pair a point, moved; lists of them too, as /InkList holds. */
function points(b: Building, v: PdfValue | undefined, move: Move): PdfValue | null {
  const items = arrayOf(resolve(b.doc, v));
  if (items === null) return null;
  if (items.some((x) => arrayOf(resolve(b.doc, x)) !== null)) return pdfArray(items.flatMap((x) => points(b, x, move) ?? []));
  const n = items.map((x) => numOf(resolve(b.doc, x)) ?? 0);
  return pdfArray(Array.from({ length: n.length >> 1 }, (_, k) => move([n[2 * k] ?? 0, n[2 * k + 1] ?? 0])).flat().map(pdfNum));
}
const PLACED = ["QuadPoints", "InkList", "L", "Vertices", "CL"] as const;

const hexOf = (hex: string): Rgb => [1, 3, 5].map((i) => Number.parseInt(hex.slice(i, i + 2), 16) / 255) as unknown as Rgb;
const near = (a: readonly number[], b: readonly number[]): boolean => a.length === b.length && a.every((v, i) => Math.abs(v - (b[i] ?? 0)) < 0.02);

/** A look with every operator that sets the mark's old colour setting the new one; null where none does. */
function recoloured(doc: ObjectDoc, d: PdfDict, was: readonly number[] | null, now: Rgb): PdfValue | null {
  const n = refOf(dictOf(resolve(doc, d.get("AP")))?.get("N"));
  const form = n === null ? null : doc.get(n);
  const data = n === null ? null : doc.decoded(n);
  if (was === null || was.length === 0 || form?.t !== "stream" || !(data instanceof Uint8Array)) return null;
  let any = false;
  const said = new TextDecoder("latin1").decode(data).replace(/((?:[-+]?\d*\.?\d+\s+){1,4})(RG|rg|G|g|K|k)(?=\s|$)/gu, (whole, given: string, op: string) => {
    if (!near(rgbOf(given.trim().split(/\s+/u).map(Number)), rgbOf(was))) return whole;
    any = true;
    return `${now.map((v) => Math.round(v * 1000) / 1000).join(" ")} ${/[a-z]/u.test(op) ? "rg" : "RG"}`;
  });
  if (!any) return null;
  return pdfStream([...form.v.dict].filter(([k]) => !["Length", "Filter", "DecodeParms"].includes(k)), latin1Bytes(said));
}

/** How words on the page are set, by their /DA, or else by the style that a viewer shows them in (/DS). */
function setIn(b: Building, d: PdfDict): { readonly style: Style; readonly size: number; readonly colour: Rgb } {
  const da = textAt(b.doc, { t: "dict", v: d }, "DA");
  const ds = textAt(b.doc, { t: "dict", v: d }, "DS") ?? "";
  const { fontName, size, color } = parseDa(da ?? "");
  const [, points] = /(\d+(?:\.\d+)?)\s*pt/u.exec(ds) ?? [];
  const [, hex] = /color:\s*(#[0-9a-f]{6})/iu.exec(ds) ?? [];
  return {
    style: styleNamed(da === null ? (/font[^:]*:\s*([^;]*)/u.exec(ds)?.[1] ?? "") : fontName),
    size: size > 0 ? size : (Number(points ?? 0) || 11),
    colour: hexOf(da === null ? (hex ?? "#000000") : color),
  };
}

/** Words on the page as they stand after the change: their box from its top left corner, and how they are drawn. */
function wordsNow(b: Building, d: PdfDict, page: PageModel, was: Rect, s: Relay): { readonly rect: Rect; readonly look: Look; readonly da: PdfValue } {
  const { note } = s;
  const self: PdfValue = { t: "dict", v: d };
  const { style, size, colour: own } = setIn(b, d);
  const colour = note.colour ?? own;
  const old = drawnLetters(textAt(b.doc, self, "Contents") ?? "");
  const said = note.text === undefined ? old : drawnLetters(note.text);
  const font = b.font(style, [said]);
  const place = note.rect ?? was;
  const natural = Math.max(0, ...old.split(/\r\n?|\n/u).map((l) => widthOf(font, l, size))) + 2 * EDGE;
  const [wide, high] = [place.x1 - place.x0, place.bottom - place.top];
  const resized = note.rect !== undefined && Math.abs(wide - (was.x1 - was.x0)) > 0.5;
  // Words that stood on lines of their own, in a box just as wide as they needed, take the room they need now.
  const free = !resized && Math.abs(was.x1 - was.x0 - natural) <= 1;
  const room = free ? Math.max(wide, displaySize(page).w - place.x0 - 8) : wide;
  const set = numOf(resolve(b.doc, d.get("Q"))) ?? 0;
  // A hair more room than the box has: its width was rounded when it was written.
  const look = wordsLook(font, wrapped(font, said, size, room - 2 * EDGE + 0.05), size, colour, free ? null : wide, set);
  const ours = (textAt(b.doc, self, "NM") ?? "").startsWith(OURS);
  const h = free || (ours && note.rect === undefined) ? look.h : Math.max(look.h, high);
  // What stands behind the words of another program's box, and round it, stays.
  const c = numbers(b.doc, d.get("C"));
  const border = numOf(resolve(b.doc, dictOf(resolve(b.doc, d.get("BS")))?.get("W"))) ?? 0;
  const ground = c === null || c.length === 0 ? "" : `q ${rgbOf(c).join(" ")} rg 0 0 ${num(look.w)} ${num(h)} re f Q `;
  const edge = border > 0 ? `q ${strokeOf(b, d) ?? "0 G"} ${border} w ${border / 2} ${border / 2} ${num(look.w - border)} ${num(h - border)} re S Q ` : "";
  const drawing = `${ground}${edge}q 1 0 0 1 0 ${num(h - look.h)} cm ${look.drawing} Q`;
  return { rect: { x0: place.x0, top: place.top, x1: place.x0 + look.w, bottom: place.top + h }, look: { ...look, h, drawing }, da: daOf(style, size, colour) };
}

/** The bytes a mark's look draws with; null where it has none that is read. */
function drawnWith(b: Building, d: PdfDict): string | null {
  const n = refOf(dictOf(resolve(b.doc, d.get("AP")))?.get("N"));
  const data = n === null || b.doc.get(n)?.t !== "stream" ? null : b.doc.decoded(n);
  return data instanceof Uint8Array ? new TextDecoder("latin1").decode(data) : null;
}
/** The operator that sets the colour of a box's border, as its look has it. */
const strokeOf = (b: Building, d: PdfDict): string | null => /(?:[-+]?\d*\.?\d+\s+){1,4}(?:RG|G|K)(?=\s|$)/u.exec(drawnWith(b, d) ?? "")?.[0] ?? null;

/** A colour of a mark, in grey, in red, green and blue, or in the four inks, as red, green and blue. */
function rgbOf(c: readonly number[]): Rgb {
  const [x = 0, y = 0, z = 0, k = 0] = c;
  if (c.length === 1) return [x, x, x];
  return c.length === 4 ? [(1 - x) * (1 - k), (1 - y) * (1 - k), (1 - z) * (1 - k)] : [x, y, z];
}

/** The look a mark has, turned with a page that stands `by` degrees otherwise than its own; null where it has none. */
function turnedLook(b: Building, d: PdfDict, by: number): PdfValue | null {
  const n = refOf(dictOf(resolve(b.doc, d.get("AP")))?.get("N"));
  const form = n === null ? null : b.doc.get(n);
  if (form?.t !== "stream") return null;
  const [p = 1, q = 0, r = 0, s = 1, e = 0, f = 0] = numbers(b.doc, form.v.dict.get("Matrix")) ?? [];
  const [cos, sin] = [Math.round(Math.cos((by * Math.PI) / 180)), Math.round(Math.sin((by * Math.PI) / 180))];
  const turn = (x: number, y: number): number[] => [x * cos - y * sin, x * sin + y * cos];
  const matrix = pdfArray([...turn(p, q), ...turn(r, s), ...turn(e, f)].map(pdfNum));
  return { t: "stream", v: { dict: new Map([...form.v.dict, ["Matrix", matrix]]), raw: form.v.raw } };
}

/** Whether a mark can be given another colour: its look has its own colour in it, or none, or is drawn anew. */
export function colours(doc: ObjectDoc, n: NoteModel): boolean {
  const d = dictOf(doc.get(n.ref));
  if (d === null) return false;
  const name = nameOf(resolve(doc, d.get("Name")));
  const drawnAnew = n.kind === "note" || n.kind === "free_text" || isQuads(n.kind) || (n.ours && (name === "AOStamp" || name === TICKS.tick || name === TICKS.cross));
  return drawnAnew || refOf(dictOf(resolve(doc, d.get("AP")))?.get("N")) === null || recoloured(doc, d, numbers(doc, d.get("C")), [0, 0, 0]) !== null;
}

/** Why the mark is not changed so; null once it is. */
export function changed(b: Building, s: Relay): string | null {
  const { note } = s;
  const n = b.model.notes.find((x) => x.anchor === note.note);
  const from = b.model.pages.find((p) => p.key === n?.page);
  const page = b.model.pages.find((p) => p.key === (note.page ?? n?.page));
  const old = n === undefined ? null : dictOf(b.doc.get(n.ref));
  if (n === undefined || from === undefined || page === undefined || old === null) return `note {${note.note}} is not in the turn's base`;
  const next = new Map(old);
  const ours = n.nm?.startsWith(OURS) ?? false;
  const name = nameOf(resolve(b.doc, old.get("Name")));
  let rect = note.rect ?? n.rect;
  const turned = turnedKeys(page);
  const look = (ap: PdfValue): void => void next.set("AP", looksAs(b.add(ap)));
  if (note.text !== undefined) {
    next.set("Contents", text(note.text));
    next.delete("RC");
  }
  next.set("M", dated(s.by));
  if (note.colour !== undefined && n.kind !== "free_text") next.set("C", rgbValue(note.colour));
  const resized = note.rect !== undefined && (Math.abs(rect.x1 - rect.x0 - (n.rect.x1 - n.rect.x0)) > 0.5 || Math.abs(rect.bottom - rect.top - (n.rect.bottom - n.rect.top)) > 0.5);
  const turn = (page.rotate - from.rotate + 360) % 360;
  if (n.kind === "free_text" && (note.text !== undefined || note.colour !== undefined || resized || turn !== 0)) {
    // Another program's words in another colour are drawn as it drew them.
    const alone = !ours && note.text === undefined && !resized && turn === 0;
    const { style, size, colour } = setIn(b, old);
    const same = alone && note.colour !== undefined ? recoloured(b.doc, old, colour, note.colour) : null;
    if (same === null) {
      const now = wordsNow(b, old, page, n.rect, s);
      rect = now.rect;
      next.set("DA", now.da);
      next.delete("RD");
      look(formOf(now.look, turned));
    } else {
      next.set("DA", daOf(style, size, note.colour ?? colour));
      look(same);
    }
    next.delete("DS");
  } else if (ours && name === "AOStamp" && (note.text !== undefined || note.colour !== undefined || resized || turn !== 0)) {
    const said = drawnLetters(note.text ?? n.text ?? "");
    const style = { bold: true, italic: false, serif: false, fixed: false };
    const colour = note.colour ?? rgbOf(numbers(b.doc, old.get("C")) ?? [0.8, 0, 0]);
    const font = b.font(style, [said]);
    // Its frame goes on being as high, and as wide as its words need, unless its box is given.
    const [wide, high] = [rect.x1 - rect.x0, rect.bottom - rect.top];
    const own = stampLook(font, said, null, colour);
    const fits = note.rect !== undefined || note.text === undefined;
    const now = stampLook(font, said, fits ? { w: wide, h: high } : { w: (own.w * high) / own.h, h: high }, colour);
    rect = { ...rect, x1: rect.x0 + now.w, bottom: rect.top + now.h };
    look(formOf(now, turned));
  } else if (ours && (name === TICKS.tick || name === TICKS.cross) && (note.colour !== undefined || note.text !== undefined || turn !== 0)) {
    const colour = note.colour ?? rgbOf(numbers(b.doc, old.get("C")) ?? [0, 0, 0]);
    const sign = note.text === undefined ? (name === TICKS.tick ? "tick" : "cross") : note.text === SIGN.tick ? "tick" : "cross";
    next.set("Name", pdfName(TICKS[sign]));
    look(formOf(tickLook(sign, rect.x1 - rect.x0, colour), turned));
  } else if (n.kind === "note") {
    if (note.colour !== undefined) look(iconLook(note.colour));
  } else if (!isQuads(n.kind)) {
    const given = note.colour === undefined ? null : recoloured(b.doc, old, numbers(b.doc, old.get("C")), note.colour);
    if (given !== null) look(given);
    const ap = turn === 0 ? null : turnedLook(b, given === null ? old : new Map([...old, ["AP", looksAs(given)]]), turn);
    if (ap !== null) look(ap);
  }
  const upright = n.kind === "note" || ((numOf(resolve(b.doc, old.get("F"))) ?? 0) & NO_ROTATE) !== 0;
  const move = moveOf(from, page, n.rect, rect);
  const box = upright ? iconRect(page, n.kind === "note" ? { ...rect, x1: rect.x0 + Math.max(ICON, rect.x1 - rect.x0) } : rect) : userBox(page, rect);
  if (note.rect !== undefined || note.page !== undefined || n.kind === "free_text" || (ours && name === "AOStamp")) next.set("Rect", boxValue(box));
  if (note.rect !== undefined || note.page !== undefined)
    for (const k of PLACED) {
      const v = points(b, old.get(k), move);
      if (v !== null) next.set(k, v);
    }
  if (isQuads(n.kind) && (note.rect !== undefined || note.colour !== undefined || note.page !== undefined)) {
    // One that only moves, or takes another colour, keeps the look that its own program gave it.
    const was = numbers(b.doc, old.get("C"));
    const kept = ours || turn !== 0 ? null : note.colour === undefined ? drawnWith(b, old) : recoloured(b.doc, old, was, note.colour);
    if (kept === null) look(markAppearance(n.kind, numbers(b.doc, next.get("Rect")) ?? box, numbers(b.doc, next.get("QuadPoints")) ?? [], note.colour ?? (was === null || was.length === 0 ? [1, 1, 0] : rgbOf(was))));
    else if (typeof kept !== "string") look(kept);
  }
  // Its popup goes along, beside its corner, and says what it says.
  const popups = popupsOf(b.doc, from, n.ref);
  for (const popup of popups) {
    const pop = dictOf(b.doc.get(popup));
    const p = numbers(b.doc, pop?.get("Rect"));
    if (pop === null) continue;
    const moved = new Map(pop);
    const [w, h] = p === null ? [0, 0] : [Math.abs((p[2] ?? 0) - (p[0] ?? 0)), Math.abs((p[3] ?? 0) - (p[1] ?? 0))];
    if (p !== null && (note.rect !== undefined || note.page !== undefined)) moved.set("Rect", boxValue([box[2], box[3] - h, box[2] + w, box[3]]));
    if (page !== from && pop.has("P")) moved.set("P", pdfRef(page.ref));
    if (note.text !== undefined && pop.has("Contents")) moved.set("Contents", text(note.text));
    b.changes.push({ ref: popup, value: pdfDict([...moved]), why: "relay" });
  }
  if (page !== from) {
    next.set("P", pdfRef(page.ref));
    next.delete("StructParent");
    const goes = [n.ref, ...popups];
    for (const ref of goes) b.left.add(ref);
    b.list(page.key, goes.map(pdfRef));
  }
  b.changes.push({ ref: n.ref, value: pdfDict([...next]), why: "relay" });
  return null;
}

