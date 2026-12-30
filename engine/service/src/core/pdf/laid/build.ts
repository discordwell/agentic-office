// The marks a caller lays, changes and puts back at places it names itself: each one's annotation and look as objects of
// the turn's update, and each page's /Annots with what comes to it and leaves it (notes/write.ts lists them).
import type { LaidMark, ObjRef, OpId, PageKey, PdfBox, PdfOp, Rect, Rgb, TurnStamp } from "@agentic-office/types";
import type { BringFile } from "../bring/annots.ts";
import { textBytes } from "../fill/text-bytes.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { Lent, standardFont } from "../fill/lend.ts";
import { drawnLetters } from "../fill/letters.ts";
import type { Listed } from "../notes/page-annots.ts";
import { ICON } from "../notes/place.ts";
import { iconAp } from "../notes/icons.ts";
import { markColour } from "../notes/inks.ts";
import { markAppearance, markSubtype } from "../notes/marked.ts";
import { iconRect, userBox, userQuads } from "../notes/space.ts";
import { turnedKeys } from "../notes/printed.ts";
import {
  dictOf,
  newRef,
  refOf,
  pdfArray,
  pdfBool,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStr,
  pdfStream,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { imageValue, type PageImage } from "../pictures/index.ts";
import { NO_FONTS, type MachineFonts, type Style } from "../print/shelf.ts";
import { displaySize } from "../read/pages.ts";
import type { PageModel, PdfModel } from "../read/index.ts";
import { putBack } from "./back.ts";
import { changed } from "./change.ts";
import {
  BASE,
  EDGE,
  formOf,
  MIDDLE,
  pictureLook,
  stampLook,
  tickLook,
  wordsLook,
  wrapped,
  type Look,
} from "./looks.ts";
import { boxRound, wordsNear } from "./near.ts";

export type LaidOp = Extract<PdfOp, { readonly op: "lay" | "relay" | "put_back" }>;
export interface LaidStep {
  readonly op: OpId;
  readonly note: LaidOp;
  readonly by: TurnStamp;
}
export const laidSteps = (steps: readonly { readonly op: OpId; readonly note: PdfOp; readonly by: TurnStamp }[]): LaidStep[] =>
  steps.flatMap(({ op, note, by }) => (note.op === "lay" || note.op === "relay" || note.op === "put_back" ? [{ op, note, by }] : []));
/** What the ops of a batch name and do not hold: pictures, other files, typefaces. */
export interface Beside {
  readonly pictures: ReadonlyMap<string, PageImage>;
  readonly files: ReadonlyMap<string, BringFile>;
  readonly faces: MachineFonts;
}
export const NOTHING_BESIDE: Beside = { pictures: new Map(), files: new Map(), faces: NO_FONTS };

export interface LaidBuilt {
  readonly changes: readonly ObjectChange[];
  readonly added: readonly { readonly op: OpId; readonly ref: ObjRef; readonly page: PageKey; readonly nm: string | null }[];
  /** What each page's /Annots gets. */
  readonly listed: ReadonlyMap<PageKey, readonly Listed[]>;
  /** What leaves the page it is on. */
  readonly left: ReadonlySet<ObjRef>;
}

/** What the building of one update shares. */
export class Building {
  readonly changes: ObjectChange[] = [];
  readonly added: LaidBuilt["added"][number][] = [];
  readonly listed: Map<PageKey, Listed[]> = new Map();
  /** Marks put back, by the file they are from and their object there, each with its object here. */
  readonly back: Map<ObjectDoc, Map<ObjRef, ObjRef>> = new Map();
  readonly left: Set<ObjRef> = new Set();
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
  readonly beside: Beside;
  readonly lent: Lent;
  /** How many new objects the update has before these. */
  readonly before: number;
  private readonly pictures = new Map<string, PdfValue>();
  constructor(doc: ObjectDoc, model: PdfModel, beside: Beside, before: number) {
    [this.doc, this.model, this.beside, this.before] = [doc, model, beside, before];
    this.lent = new Lent(doc, beside.faces, this.changes, before);
  }
  /** The reference the next new object takes, or the `ahead`th after it. */
  next(ahead = 0): ObjRef {
    return newRef(this.doc, this.before + this.changes.filter((c) => c.ref === "new").length + ahead);
  }
  add(value: PdfValue): PdfValue {
    const ref = this.next();
    this.changes.push({ ref: "new", value, why: "note" });
    return pdfRef(ref);
  }
  list(page: PageKey, refs: readonly PdfValue[], under?: ReadonlySet<ObjRef>): void {
    this.listed.set(page, [...(this.listed.get(page) ?? []), ...refs.map((value) => ({ value, ...(under === undefined ? {} : { under }) }))]);
  }
  /** A picture's object, once however often it is laid. */
  picture(name: string, image: PageImage): PdfValue {
    const had = this.pictures.get(name) ?? imageAdded(this, image);
    this.pictures.set(name, had);
    return had;
  }
  /** A typeface of a style that has the letters, else the plain one, which leaves out those it lacks. */
  font(style: Style, texts: readonly string[]): DrawFont {
    return this.lent.styled("", style, texts) ?? standardFont(this.doc, style);
  }
}
const imageAdded = (b: Building, image: PageImage): PdfValue => b.add(imageValue(image, b));

export const BLACK: Rgb = [0, 0, 0];
const RED: Rgb = [0.8, 0, 0];
export const PRINT = 4;
/** Print, NoZoom and NoRotate: an icon prints and keeps its size and stands upright. */
const ICON_FLAGS = 28;
export const text = (t: string): PdfValue => pdfStr(textBytes(t));
export const dated = (by: TurnStamp): PdfValue => pdfStr(latin1Bytes(`D:${by.date.slice(0, 19).replace(/[-:T]/gu, "")}Z`));
export const boxValue = (b: PdfBox): PdfValue => pdfArray(b.map(pdfNum));
export const rgbValue = (c: readonly number[]): PdfValue => pdfArray(c.map(pdfNum));
export const looksAs = (ap: PdfValue): PdfValue => pdfDict([["N", ap]]);
const at = (x: number, top: number, w: number, h: number): Rect => ({ x0: x, top, x1: x + w, bottom: top + h });
/** The names a viewer has for the plain typefaces in a /DA. */
const DA_NAME = ({ serif, fixed }: Style): string => (fixed ? "Cour" : serif ? "TiRo" : "Helv");
export const daOf = (style: Style, size: number, colour: Rgb): PdfValue =>
  pdfStr(latin1Bytes(`/${DA_NAME(style)} ${Math.round(size * 100) / 100} Tf ${colour.map((v) => Math.round(v * 1000) / 1000).join(" ")} rg`));

export const iconLook = (colour: readonly number[]): PdfValue =>
  pdfStream([["Type", pdfName("XObject")], ["Subtype", pdfName("Form")], ["BBox", boxValue([0, 0, ICON, ICON])]], iconAp(colour));

/** The box round the quads, in display space. */
export const around = (rects: readonly Rect[]): Rect => ({
  x0: Math.min(...rects.map((r) => r.x0)),
  top: Math.min(...rects.map((r) => r.top)),
  x1: Math.max(...rects.map((r) => r.x1)),
  bottom: Math.max(...rects.map((r) => r.bottom)),
});

/** A mark's own keys, its box as the page is shown, and its look. */
interface Drawn {
  readonly rect: Rect;
  readonly subtype: string;
  readonly keys: readonly (readonly [string, PdfValue])[];
  readonly ap: PdfValue;
  readonly words: string;
  /** Its words open beside it at a click. */
  readonly popup: boolean;
}

/** How far from a page's right edge words typed onto it go on to the next line. */
const MARGIN = 8;

export function wordsDrawn(b: Building, page: PageModel, m: Extract<LaidMark, { kind: "words" }>): { readonly look: Look; readonly rect: Rect; readonly style: Style; readonly size: number } {
  const near = wordsNear(b.doc, page, m.at);
  const size = m.size ?? near.size;
  const said = drawnLetters(m.text);
  const font = b.font(near.style, [said]);
  const room = m.width ?? Math.max(4 * size, displaySize(page).w - m.at.x - MARGIN);
  const look = wordsLook(font, wrapped(font, said, size, room), size, m.colour ?? BLACK);
  const top = m.at.top + MIDDLE * size - BASE * size - EDGE;
  return { look, rect: at(m.at.x - EDGE, top, m.width === null ? look.w : m.width + 2 * EDGE, look.h), style: near.style, size };
}

function drawn(b: Building, page: PageModel, m: LaidMark): Drawn | string {
  const turned = turnedKeys(page);
  switch (m.kind) {
    case "note": {
      const colour = m.colour ?? markColour("icon", null);
      const keys = [["Name", pdfName("Comment")], ["C", rgbValue(colour)], ["Open", pdfBool(false)]] as const;
      return { rect: at(m.at.x, m.at.top, ICON, ICON), subtype: "Text", keys, ap: iconLook(colour), words: m.text, popup: true };
    }
    case "highlight":
    case "underline":
    case "strikeout":
    case "squiggly": {
      const colour = m.colour ?? (m.kind === "highlight" ? markColour("highlight", null) : m.kind === "underline" ? markColour("underline", null) : RED);
      const rect = around(m.quads);
      const quads = userQuads(page, m.quads);
      const keys = [["QuadPoints", pdfArray(quads.map(pdfNum))], ["C", rgbValue(colour)]] as const;
      return { rect, subtype: "", keys, ap: markAppearance(m.kind, userBox(page, rect), quads, colour), words: m.text, popup: m.text !== "" };
    }
    case "stamp": {
      const colour = m.colour ?? RED;
      const style: Style = { bold: true, italic: false, serif: false, fixed: false };
      const said = drawnLetters(m.text);
      const look = stampLook(b.font(style, [said]), said, m.width === null ? null : { w: m.width }, colour);
      const keys = [["Name", pdfName("AOStamp")], ["C", rgbValue(colour)]] as const;
      return { rect: at(m.at.x, m.at.top, look.w, look.h), subtype: "Stamp", keys, ap: formOf(look, turned), words: m.text, popup: false };
    }
    case "words": {
      const { look, rect, style, size } = wordsDrawn(b, page, m);
      const none = pdfDict([["W", pdfNum(0)]]);
      const keys = [["DA", daOf(style, size, m.colour ?? BLACK)], ["Q", pdfNum(0)], ["BS", none], ["IT", pdfName("FreeTextTypeWriter")]] as const;
      return { rect, subtype: "FreeText", keys, ap: formOf({ ...look, w: rect.x1 - rect.x0 }, turned), words: m.text, popup: false };
    }
    case "tick": {
      const box = m.size === null ? boxRound(page, m.at) : null;
      const size = m.size ?? (box === null ? 10 : Math.min(box.x1 - box.x0, box.bottom - box.top) * 0.9);
      const middle = box === null ? m.at : { x: (box.x0 + box.x1) / 2, top: (box.top + box.bottom) / 2 };
      const colour = m.colour ?? BLACK;
      const look = tickLook(m.sign, size, colour);
      const keys = [["Name", pdfName(TICKS[m.sign])], ["C", rgbValue(colour)]] as const;
      return { rect: at(middle.x - size / 2, middle.top - size / 2, size, size), subtype: "Stamp", keys, ap: formOf(look, turned), words: SIGN[m.sign], popup: false };
    }
    case "picture": {
      const image = b.beside.pictures.get(m.picture);
      if (image === undefined) return `the picture ${m.picture} is not given`;
      const look = pictureLook(image, b.picture(m.picture, image), m.width);
      return { rect: at(m.at.x, m.at.top, look.w, look.h), subtype: "Stamp", keys: [["Name", pdfName("AOPicture")]], ap: formOf(look, turned), words: "", popup: false };
    }
  }
}
export const TICKS = { tick: "AOTick", cross: "AOCross" } as const;
export const SIGN = { tick: "\u2713", cross: "\u2717" } as const;

/** A mark's popup, closed, beside its top right corner. */
const popupOf = (parent: PdfValue, [, , x1, y1]: PdfBox): PdfValue =>
  pdfDict([
    ["Type", pdfName("Annot")],
    ["Subtype", pdfName("Popup")],
    ["Rect", boxValue([x1, y1 - 100, x1 + 220, y1])],
    ["Parent", parent],
    ["Open", pdfBool(false)],
    ["F", pdfNum(ICON_FLAGS)],
  ]);

function lay(b: Building, s: LaidStep & { readonly note: Extract<LaidOp, { op: "lay" }> }): string | null {
  const page = b.model.pages.find((p) => p.key === s.note.page);
  if (page === undefined) return `no page ${s.note.page}`;
  const { mark, nm } = s.note;
  const d = drawn(b, page, mark);
  if (typeof d === "string") return d;
  const box = mark.kind === "note" ? iconRect(page, d.rect) : userBox(page, d.rect);
  const ap = b.add(d.ap);
  const self = b.next();
  const who = s.by.author.trim();
  const popup = d.popup ? b.next(1) : null;
  b.add(
    pdfDict([
      ["Type", pdfName("Annot")],
      ["Subtype", "quads" in mark ? markSubtype(mark.kind) : pdfName(d.subtype)],
      ["Rect", boxValue(box)],
      ["Contents", text(d.words)],
      ...(who === "" ? [] : [["T", text(who)] as const]),
      ["M", dated(s.by)],
      ["CreationDate", dated(s.by)],
      ["NM", text(nm)],
      ["F", pdfNum(mark.kind === "note" ? ICON_FLAGS : PRINT)],
      ["P", pdfRef(page.ref)],
      ...d.keys,
      ...(popup === null ? [] : [["Popup", pdfRef(popup)] as const]),
      ["AP", looksAs(ap)],
    ]),
  );
  b.list(page.key, [pdfRef(self), ...(popup === null ? [] : [b.add(popupOf(pdfRef(self), box))])]);
  b.added.push({ op: s.op, ref: self, page: page.key, nm });
  return null;
}

/** The steps with each mark that is put back after the one it answers, whose object it names. */
function answersLast(steps: readonly LaidStep[], beside: Beside): LaidStep[] {
  const deep = ({ note }: LaidStep): number => {
    const doc = note.op === "put_back" ? beside.files.get(note.from)?.doc : undefined;
    let n = 0;
    for (let ref = note.op === "put_back" ? note.ref : null; ref !== null && doc !== undefined && n < 50; n++) ref = refOf(dictOf(doc.get(ref))?.get("IRT"));
    return n;
  };
  return [...steps].sort((x, y) => deep(x) - deep(y));
}

/** The laid marks of a turn, the first of their new objects being the `before`th of the update; or why one cannot be. */
export function buildLaid(doc: ObjectDoc, model: PdfModel, steps: readonly LaidStep[], before: number, beside: Beside): LaidBuilt | string {
  const b = new Building(doc, model, beside, before);
  for (const s of answersLast(steps, beside)) {
    const { note } = s;
    const wrong =
      note.op === "lay" ? lay(b, { ...s, note }) : note.op === "relay" ? changed(b, { ...s, note }) : putBack(b, { ...s, note });
    if (wrong !== null) return wrong;
  }
  if (!b.lent.finish()) return "a typeface at hand cannot be taken apart";
  return b;
}
