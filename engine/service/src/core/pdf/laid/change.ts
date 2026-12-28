// A mark that is there, anybody's, changed as a caller asks: other words, another colour, another place or size, another
// page. What is not asked stays. A look is drawn anew only where it no longer shows what the mark is: a look is laid into
// its /Rect by every viewer, so a mark that only moves keeps the one it has.
import type { NoteModel } from "@agentic-office/contracts";
import type { PageKey, Rect, Rgb } from "@agentic-office/types";
import { textWidth } from "../fill/fonts.ts";
import { styleNamed } from "../fill/lend.ts";
import { parseDa } from "../form/index.ts";
import { ICON } from "../notes/place.ts";
import { markAppearance } from "../notes/marked.ts";
import { iconRect, userBox, userPoint } from "../notes/space.ts";
import { turnedKeys } from "../notes/printed.ts";
import { arrayOf, dictOf, nameOf, numOf, pdfArray, pdfDict, pdfNum, pdfRef, pdfStream, refOf, type PdfDict, type PdfValue } from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { displaySize, toDisplayPoint } from "../read/pages.ts";
import { OURS, type PageModel } from "../read/index.ts";
import { numbers, resolve, textAt } from "../read/values.ts";
import { boxValue, daOf, dated, iconLook, looksAs, rgbValue, text, TICKS, type Building, type LaidOp, type LaidStep } from "./build.ts";
import { EDGE, formOf, stampLook, tickLook, wordsLook, wrapped, type Look } from "./looks.ts";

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
function recoloured(b: Building, d: PdfDict, was: readonly number[] | null, now: Rgb): PdfValue | null {
  const n = refOf(dictOf(resolve(b.doc, d.get("AP")))?.get("N"));
  const form = n === null ? null : b.doc.get(n);
  const data = n === null ? null : b.doc.decoded(n);
  if (was === null || form?.t !== "stream" || !(data instanceof Uint8Array)) return null;
  let any = false;
  const said = new TextDecoder("latin1").decode(data).replace(/((?:[-+]?\d*\.?\d+\s+){1,4})(RG|rg|G|g|K|k)(?=\s|$)/gu, (whole, given: string, op: string) => {
    if (!near(given.trim().split(/\s+/u).map(Number), was)) return whole;
    any = true;
    return `${now.map((v) => Math.round(v * 1000) / 1000).join(" ")} ${/[a-z]/u.test(op) ? "rg" : "RG"}`;
  });
  if (!any) return null;
  return pdfStream([...form.v.dict].filter(([k]) => !["Length", "Filter", "DecodeParms"].includes(k)), latin1Bytes(said));
}

/** Words on the page as they stand after the change: their box from its top left corner, and how they are drawn. */
function wordsNow(b: Building, d: PdfDict, page: PageModel, was: Rect, s: Relay): { readonly rect: Rect; readonly look: Look; readonly da: PdfValue } {
  const { note } = s;
  const da = parseDa(textAt(b.doc, { t: "dict", v: d }, "DA") ?? "");
  const style = styleNamed(da.fontName);
  const size = da.size > 0 ? da.size : 11;
  const colour = note.colour ?? hexOf(da.color);
  const said = note.text ?? textAt(b.doc, { t: "dict", v: d }, "Contents") ?? "";
  const font = b.font(style, [said]);
  const place = note.rect ?? was;
  const old = (textAt(b.doc, { t: "dict", v: d }, "Contents") ?? "").split(/\r\n?|\n/u);
  const natural = Math.max(0, ...old.map((l) => textWidth(font, font.encode(l).codes, size))) + 2 * EDGE;
  const resized = note.rect !== undefined && Math.abs(place.x1 - place.x0 - (was.x1 - was.x0)) > 0.5;
  // Words that stood on lines of their own, in a box no wider than they needed, take the room they need now.
  const free = !resized && was.x1 - was.x0 <= natural + size;
  const room = free ? Math.max(was.x1 - was.x0, displaySize(page).w - place.x0 - 8) : place.x1 - place.x0;
  const look = wordsLook(font, wrapped(font, said, size, room - 2 * EDGE), size, colour);
  const w = free ? look.w : place.x1 - place.x0;
  const h = Math.max(look.h, note.rect === undefined ? 0 : place.bottom - place.top);
  // What stands behind the words of another program's box, and round it, stays.
  const c = numbers(b.doc, d.get("C"));
  const border = numOf(resolve(b.doc, dictOf(resolve(b.doc, d.get("BS")))?.get("W"))) ?? 0;
  const ground = c?.length === 3 ? `q ${c.join(" ")} rg 0 0 ${w.toFixed(2)} ${h.toFixed(2)} re f Q ` : "";
  const edge = border > 0 ? `q 0 G ${border} w ${border / 2} ${border / 2} ${(w - border).toFixed(2)} ${(h - border).toFixed(2)} re S Q ` : "";
  const drawing = `${ground}${edge}q 1 0 0 1 0 ${(h - look.h).toFixed(3)} cm ${look.drawing} Q`;
  return { rect: { x0: place.x0, top: place.top, x1: place.x0 + w, bottom: place.top + h }, look: { ...look, w, h, drawing }, da: daOf(style, size, colour) };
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
  const other = from.rotate !== page.rotate;
  if (n.kind === "free_text" && (note.text !== undefined || note.colour !== undefined || resized || other)) {
    const now = wordsNow(b, old, page, n.rect, s);
    rect = now.rect;
    next.set("DA", now.da);
    for (const k of ["RD", "DS"]) next.delete(k);
    look(formOf(now.look, turned));
  } else if (ours && name === "AOStamp" && (note.text !== undefined || note.colour !== undefined || other)) {
    const said = note.text ?? n.text ?? "";
    const style = { bold: true, italic: false, serif: false, fixed: false };
    const colour = note.colour ?? ((numbers(b.doc, old.get("C")) ?? [0.8, 0, 0]) as unknown as Rgb);
    const font = b.font(style, [said]);
    // As large as it was: its frame goes on being as high, and as wide as its words need.
    const high = rect.bottom - rect.top;
    const own = stampLook(font, said, null, colour);
    const now = resized ? stampLook(font, said, rect.x1 - rect.x0, colour) : stampLook(font, said, (own.w * high) / own.h, colour);
    rect = { ...rect, x1: rect.x0 + now.w, bottom: rect.top + now.h };
    look(formOf(now, turned));
  } else if (ours && (name === TICKS.tick || name === TICKS.cross) && (note.colour !== undefined || other)) {
    const colour = note.colour ?? ((numbers(b.doc, old.get("C")) ?? [0, 0, 0]) as unknown as Rgb);
    look(formOf(tickLook(name === TICKS.tick ? "tick" : "cross", rect.x1 - rect.x0, colour), turned));
  } else if (n.kind === "note" && note.colour !== undefined) look(iconLook(note.colour));
  else if (other && !isQuads(n.kind) && n.kind !== "note") return `its look is drawn for a page turned otherwise`;
  else if (note.colour !== undefined && !isQuads(n.kind)) {
    const ap = recoloured(b, old, numbers(b.doc, old.get("C")), note.colour);
    if (ap === null) return "its colour is part of a drawing of its own";
    look(ap);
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
    const quads = numbers(b.doc, next.get("QuadPoints")) ?? [];
    const c = note.colour ?? numbers(b.doc, old.get("C")) ?? [1, 1, 0];
    look(markAppearance(n.kind, numbers(b.doc, next.get("Rect")) ?? box, quads, c.length === 3 ? c : [1, 1, 0]));
  }
  // Its popup goes along, beside its corner.
  const popup = refOf(old.get("Popup"));
  const pop = popup === null ? null : dictOf(b.doc.get(popup));
  if (popup !== null && pop !== null && (note.rect !== undefined || note.page !== undefined)) {
    const p = numbers(b.doc, pop.get("Rect")) ?? [0, 0, 220, 100];
    const [w, h] = [Math.abs((p[2] ?? 0) - (p[0] ?? 0)), Math.abs((p[3] ?? 0) - (p[1] ?? 0))];
    const moved = pdfDict([...new Map(pop).set("Rect", boxValue([box[2], box[3] - h, box[2] + w, box[3]]))]);
    b.changes.push({ ref: popup, value: moved, why: "relay" });
  }
  if (page !== from) {
    next.set("P", pdfRef(page.ref));
    next.delete("StructParent");
    const goes = [n.ref, ...(popup === null ? [] : [popup])];
    for (const ref of goes) b.left.add(ref);
    b.list(page.key as PageKey, ...goes.map(pdfRef));
  }
  b.changes.push({ ref: n.ref, value: pdfDict([...next]), why: "relay" });
  return null;
}

