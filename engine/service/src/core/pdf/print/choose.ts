// The fonts a new line is set in: for each class of its letters one face that holds them all. The font of the line it
// is like, where that holds them; the same face elsewhere in the file; then the machine's own of that name or its
// kind, a part of it embedded; then one of the fourteen every reader has.
import type { ObjRef } from "@agentic-office/types";
import { agreedOn, type Agreed } from "../face/agree.ts";
import { PartFont } from "../face/part.ts";
import type { Sfnt } from "../face/sfnt.ts";
import { fontFrom, measuredFonts, type DrawFont } from "../fill/fonts.ts";
import { pdfDict, pdfName, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { pageTree } from "../read/index.ts";
import type { Faces } from "../words/faces.ts";
import type { Look } from "./look.ts";
import { isWide, unassigned, type Class, type Region } from "./script.ts";
import { nameKey, nameless, usual, widthsApart, withTwins, type MachineFonts, type Style } from "./shelf.ts";

/** Letters set in one font: their codes, and how far each moves on at a size of one. */
export interface SetRun {
  readonly font: DrawFont;
  /** `more`: what of a blank's width `w` its font does not give it, in a line set from side to side. */
  readonly letters: readonly { readonly ch: string; readonly code: number; readonly w: number; readonly more?: number }[];
}
/** A blank a font draws none of: a move of a quarter of its size. */
const BLANK = { ch: " ", code: -1, w: 0.25 };
export interface SetText {
  readonly runs: readonly SetRun[];
  /** The families of the machine that stand in for the one named, or the line's own. */
  readonly instead: readonly { readonly wanted: string; readonly used: string }[];
}

/** One of the fourteen fonts every reader has, for Latin letters, where neither the file nor the machine has another. */
function standard(doc: ObjectDoc, s: Style): DrawFont | null {
  const family = s.fixed ? "Courier" : s.serif ? "Times-Roman" : s.bold ? "Helvetica-Bold" : "Helvetica";
  return fontFrom(doc, "AOFace", pdfDict([
    ["Type", pdfName("Font")],
    ["Subtype", pdfName("Type1")],
    ["BaseFont", pdfName(family)],
    ["Encoding", pdfName("WinAnsiEncoding")],
  ]));
}

/** The fonts at hand for one change of a file: its own, and the parts of the machine's it embeds. */
export class Fonts {
  private readonly doc: ObjectDoc;
  private readonly faces: Faces;
  private readonly machine: MachineFonts;
  /** Gives an object its number before its value is known, and takes that value once it is. */
  private readonly hold: () => { readonly ref: ObjRef; readonly fill: (value: PdfValue) => void };
  private readonly next: (value: PdfValue) => ObjRef;
  private readonly parts = new Map<Sfnt, { readonly font: PartFont; readonly fill: (value: PdfValue) => void }>();
  private own: DrawFont[] | null = null;
  private readonly agreed = new Map<DrawFont, Agreed>();
  /** The file declares PDF/A, which takes no font that is not embedded. */
  private readonly archived: boolean;
  constructor(doc: ObjectDoc, faces: Faces, machine: MachineFonts, archived: boolean, make: { readonly hold: Fonts["hold"]; readonly next: Fonts["next"] }) {
    [this.doc, this.faces, this.machine, this.archived, this.hold, this.next] = [doc, faces, machine, archived, make.hold, make.next];
  }

  private partOf(face: Sfnt): PartFont {
    const had = this.parts.get(face);
    if (had !== undefined) return had.font;
    const { ref, fill } = this.hold();
    const font = new PartFont(face, ref);
    this.parts.set(face, { font, fill });
    return font;
  }
  /** The parts' objects written, once every letter is set; false where a font's outlines cannot be taken apart. */
  finish(): boolean {
    return [...this.parts.values()].every(({ font, fill }) => {
      const value = font.written(this.next);
      if (value !== null) fill(value);
      return value !== null;
    });
  }

  /** What a font of the file's has wrong with a code of it, which leaves the letter blank to some readers. */
  private agreedOf(font: DrawFont): Agreed {
    const now = this.agreed.get(font) ?? agreedOn(this.doc, font);
    this.agreed.set(font, now);
    return now;
  }

  /**
   * `text` in `font`; null where it lacks a letter, or some readers would not draw one. A blank it lacks takes a
   * quarter of its size.
   */
  private setIn(font: DrawFont, text: string): SetRun | null {
    if (font instanceof PartFont) {
      const letters = [...text].map((ch) => {
        const code = font.encode(ch).codes[0];
        return code === undefined ? (ch === " " ? BLANK : null) : { ch, code, w: font.width(code) / 1000 };
      });
      return letters.includes(null) ? null : { font, letters: letters.flatMap((l) => l ?? []) };
    }
    const { codes, missing } = this.faces.codes(font, text);
    const agreed = this.agreedOf(font);
    if (missing.length > 0 || [...text].some((ch, k) => ch !== " " && agreed.fault(codes[k] ?? 0) !== null)) return null;
    return {
      font,
      letters: [...text].map((ch, k) => {
        const code = codes[k] ?? null;
        return code === null ? BLANK : { ch, code, w: font.width(code) / 1000 };
      }),
    };
  }
  /** The file's fonts of the face `name` names, but `not`. */
  private sameFace(name: string, not: DrawFont | null): DrawFont[] {
    this.own ??= measuredFonts(this.doc, pageTree(this.doc));
    const bare = (n: string): string => n.replace(/^[A-Z]{6}\+/u, "");
    return this.own.filter((f) => f !== not && bare(f.baseFont) === bare(name));
  }
  private ofMachine(families: readonly string[], style: Style, text: string): PartFont | null {
    const face = this.machine.face({ families, style, text });
    return face === null ? null : this.partOf(face);
  }

  /**
   * The machine's face for text beside letters of `like`, of its style, or of any where its name tells none: the one
   * whose letters are nearest as wide.
   */
  private likest(like: DrawFont, style: Style, text: string): PartFont | null {
    const widths = this.faces.widths(like);
    const any = nameless(like.baseFont);
    const styles = any ? [style.serif, !style.serif].flatMap((serif) => [style.bold, !style.bold].map((bold) => ({ ...style, serif, bold }))) : [style];
    const faces = styles.flatMap((s) => usual(null, s).flatMap((family) => this.machine.face({ families: [family], style: s, text }) ?? []));
    const near = faces.flatMap((face) => {
      const apart = widthsApart(face, widths);
      return apart === null ? [] : [{ face, apart }];
    });
    const best = near.reduce<(typeof near)[number] | null>((a, b) => (a === null || b.apart < a.apart ? b : a), null);
    return best === null ? null : this.partOf(best.face);
  }

  /** The font for letters of one class: the first that holds them all. */
  private fontFor(text: string, cls: Class, look: Look, named: string | null, region: Region): DrawFont | null {
    const style = look.style;
    const holds = (f: DrawFont | null): DrawFont | null => (f !== null && this.setIn(f, text) !== null ? f : null);
    const like = look.fonts[cls];
    if (named === null) {
      const own = holds(like) ?? (like === null ? null : (this.sameFace(like.baseFont, like).find((f) => holds(f) !== null) ?? null));
      if (own !== null) return own;
    }
    const wanted = named !== null ? withTwins(named) : like === null ? [] : withTwins(like.baseFont);
    const general = usual(cls === "wide" ? region : null, style);
    return (
      (named === null && like !== null && cls === "plain" && !style.fixed ? (this.ofMachine(wanted, style, text) ?? this.likest(like, style, text)) : null) ??
      this.ofMachine([...wanted, ...general], style, text) ??
      this.ofMachine([], style, text) ??
      (cls === "plain" && !this.archived ? holds(standard(this.doc, style)) : null)
    );
  }

  /**
   * The font of each letter of one class: one for all of them, that of the lines `among` it where one holds theirs too,
   * else for each the first that holds it.
   */
  private fontsFor(letters: string, among: string, cls: Class, look: Look, named: string | null, region: Region): Map<string, DrawFont> {
    const one = this.fontFor(letters + among, cls, look, named, region) ?? this.fontFor(letters, cls, look, named, region);
    return new Map(
      [...letters].flatMap((ch) => {
        const font = one ?? this.fontFor(ch, cls, look, named, region);
        return font === null ? [] : [[ch, font] as const];
      }),
    );
  }

  /** A text set, in one font with the text `among` it where one holds both; or the letters no font at hand holds. */
  set(text: string, among: string, look: Look, named: string | null, region: Region): SetText | { readonly missing: readonly string[] } {
    const fonts = new Map<string, DrawFont>();
    const letters = [...new Set(text.replaceAll(" ", ""))];
    for (const cls of ["plain", "wide"] as const) {
      const of = (list: readonly string[]): string => list.filter((ch) => isWide(ch) === (cls === "wide")).join("");
      const all = of(letters);
      const others = of([...new Set(among.replaceAll(" ", ""))].filter((ch) => !letters.includes(ch) && !unassigned(ch)));
      if (all !== "") for (const [ch, font] of this.fontsFor(all, others, cls, look, named, region)) fonts.set(ch, font);
    }
    const missing = letters.filter((ch) => unassigned(ch) || !fonts.has(ch));
    if (missing.length > 0) return { missing };
    const runs: { font: DrawFont; text: string }[] = [];
    for (const ch of text) {
      const last = runs.at(-1);
      const font = fonts.get(ch) ?? last?.font;
      if (font === undefined) continue;
      if (last?.font === font) last.text += ch;
      else runs.push({ font, text: ch });
    }
    const set = runs.flatMap((r) => this.setIn(r.font, r.text) ?? []);
    return { runs: set, instead: this.insteadOf(set, look, named) };
  }

  private insteadOf(set: readonly SetRun[], look: Look, named: string | null): SetText["instead"] {
    const parts = [...new Set(set.map((r) => r.font))].flatMap((f) => (f instanceof PartFont ? [f] : []));
    return parts.flatMap((f) => {
      const cls: Class = set.some((r) => r.font === f && r.letters.some((l) => isWide(l.ch))) ? "wide" : "plain";
      const wanted = named ?? look.fonts[cls]?.baseFont ?? null;
      const same = wanted !== null && f.names.some((n) => nameKey(n) === nameKey(wanted));
      return wanted === null || same ? [] : [{ wanted: wanted.replace(/^[A-Z]{6}\+/u, ""), used: f.family }];
    });
  }
}
