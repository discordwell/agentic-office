// A typeface for a value whose field's own has not all its letters: one that every viewer draws, else a part of one at
// hand, which goes into the file with the letters it draws and no others. The field's own settings stay as they are.
import type { ObjRef } from "@agentic-office/types";
import { PartFont } from "../face/part.ts";
import { nameOf, newRef, pdfDict, pdfName, PDF_NULL, type ObjectChange, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import type { FaceAsk, MachineFonts, Style } from "../print/shelf.ts";
import type { Drawing } from "./appearance.ts";
import { drawnLetters } from "./letters.ts";
import { drawFont, fontFrom, resourceFont, type DrawFont } from "./fonts.ts";
import { at } from "../read/values.ts";

const SERIF =
  /times|(?<!sans.?)serif|roman|nimbusrom|^(?:[A-Z]{6}\+)?(?:cmr|sfrm|lmr|ptmr)|georgia|garamond|cambria|minion|palat|baskerv|caslon|bodoni|didot|century|charter|bookman|antiqua|tinos|caladea|song|mincho|batang|TiRo|TiBo|TiIt|TiBI/iu;

/** What a font's name says of its style. */
export const styleNamed = (name: string): Style => ({
  bold: /bold|black|heavy|semib|HeBo|TiBo|CoBo|HeBI|TiBI|CoBI/iu.test(name),
  italic: /ital|obliq|HeOb|TiIt|CoOb|HeBI|TiBI|CoBI/iu.test(name),
  serif: SERIF.test(name),
  fixed: /cour|mono|consol|CoBo|CoOb|CoBI/iu.test(name),
});

/** One of the fourteen typefaces that every viewer has, by its style. */
export function standardName({ bold, italic, serif, fixed }: Style): string {
  if (serif && !fixed) return `Times-${bold ? (italic ? "BoldItalic" : "Bold") : italic ? "Italic" : "Roman"}`;
  const look = `${bold ? "Bold" : ""}${italic ? "Oblique" : ""}`;
  return `${fixed ? "Courier" : "Helvetica"}${look === "" ? "" : `-${look}`}`;
}

/** It as a font to draw in, a dictionary of its own and no object: the letters of Western Europe. */
export function standardFont(doc: ObjectDoc, style: Style): DrawFont {
  const base = standardName(style);
  const dict = pdfDict([
    ["Type", pdfName("Font")],
    ["Subtype", pdfName("Type1")],
    ["BaseFont", pdfName(base)],
    ["Encoding", pdfName("WinAnsiEncoding")],
  ]);
  const font = fontFrom(doc, `AO${base.replace("-", "")}`, dict);
  if (font === null) throw new Error(`no font ${base}`);
  return font;
}

/** Letters that stand as they are given: none that runs to the left or joins its neighbours, which takes a layout of its own. */
const SHAPED = /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Devanagari}\p{Script=Bengali}\p{Script=Tamil}\p{Script=Thai}\p{Script=Khmer}\p{Script=Myanmar}]/u;

/** The words a drawing shows. */
export const wordsOf = (d: Drawing): string[] => (d.kind === "text" ? [d.text] : d.chosen.map((i) => d.rows[i] ?? ""));

const missing = (font: DrawFont, texts: readonly string[]): boolean => texts.some((t) => font.encode(t).missing.some((c) => c.trim() !== ""));

/** What a style's typeface at hand is asked by. */
const askOf = (named: string, style: Style, texts: readonly string[]): FaceAsk[] => {
  const text = [...new Set(texts.join(""))].filter((c) => c.trim() !== "").join("");
  return [
    { families: [named], style, text },
    { families: [], style, text },
  ];
};

/** The name of the typeface a field's words are to be in, whether or not the form has it. */
const namedFont = (doc: ObjectDoc, name: string): string => nameOf(at(doc, resourceFont(doc, name), "BaseFont")) ?? name;

/** Whether the words can be drawn in the field's own typeface or in a lent one. */
export function canDraw(doc: ObjectDoc, name: string, texts: readonly string[], machine: MachineFonts): boolean {
  const own = drawFont(doc, name);
  if (own !== null && !missing(own, texts)) return true;
  const base = namedFont(doc, name);
  if (!missing(standardFont(doc, styleNamed(base)), texts)) return true;
  if (texts.some((t) => SHAPED.test(t))) return false;
  return askOf(base, styleNamed(base), texts).some((ask) => machine.face(ask) !== null);
}

/** The letters of a text that no typeface draws, neither one that every viewer has nor one at hand: none where one typeface has them all. */
export function lacking(doc: ObjectDoc, text: string, machine: MachineFonts): string[] {
  const plain = standardFont(doc, PLAIN);
  const said = drawnLetters(text).replace(/[\r\n]/gu, "");
  if (!missing(plain, [said])) return [];
  const has = (t: string): boolean => askOf("", PLAIN, [t]).some((ask) => machine.face(ask) !== null);
  const others = [...new Set(said)].filter((c) => missing(plain, [c]));
  const none = others.filter((c) => SHAPED.test(c) || !has(c));
  return none.length > 0 || has(said) ? none : others;
}
const PLAIN: Style = { bold: false, italic: false, serif: false, fixed: false };

/** The typefaces lent to one update. `changes` takes the objects of those put into the file. */
export class Lent {
  private readonly parts = new Map<unknown, { readonly font: PartFont; readonly at: number }>();
  private readonly doc: ObjectDoc;
  private readonly machine: MachineFonts;
  private readonly changes: ObjectChange[];
  /** How many new objects the update has before the first of `changes`. */
  private readonly before: number;
  constructor(doc: ObjectDoc, machine: MachineFonts, changes: ObjectChange[], before = 0) {
    [this.doc, this.machine, this.changes, this.before] = [doc, machine, changes, before];
  }

  private add(value: PdfValue): { readonly at: number; readonly ref: ObjRef } {
    const k = this.before + this.changes.filter((c) => c.ref === "new").length;
    const at = this.changes.push({ ref: "new", value, why: "fill" }) - 1;
    return { at, ref: newRef(this.doc, k) };
  }

  /** The typeface for these words: `own` where it has them all, or where none else has. */
  font(own: DrawFont | null, name: string, texts: readonly string[]): DrawFont | null {
    if (own !== null && !missing(own, texts)) return own;
    const base = namedFont(this.doc, name);
    return this.styled(base, styleNamed(base), texts) ?? own;
  }

  /** A typeface of this style, or named `base`, that has every letter of the words; null where none has. */
  styled(base: string, style: Style, texts: readonly string[]): DrawFont | null {
    const standard = standardFont(this.doc, style);
    if (!missing(standard, texts)) return standard;
    for (const ask of askOf(base, style, texts)) {
      const face = this.machine.face(ask);
      if (face === null) continue;
      const had = this.parts.get(face);
      if (had !== undefined) return had.font;
      const { at, ref } = this.add(PDF_NULL);
      const font = new PartFont(face, ref);
      this.parts.set(face, { font, at });
      return font;
    }
    return null;
  }

  /** The fonts' own objects, once every letter is set; false where one cannot be taken apart. */
  finish(): boolean {
    return [...this.parts.values()].every(({ font, at }) => {
      const value = font.written((v) => this.add(v).ref);
      if (value !== null) this.changes[at] = { ref: "new", value, why: "fill" };
      return value !== null;
    });
  }
}
