// A file's theme where the joined file has another: a word in a theme font keeps its face, and a thing in a theme
// colour its colour, written out where the two themes differ; a link to a font or colour both have stays a link.
import {
  readDeckTheme,
  readThemeFontLang,
  resolveThemeFont,
  type ThemeFontLang,
  type ThemeFontScheme,
} from "../styles/index.ts";
import type { Named } from "../wml/index.ts";
import {
  attributesOf,
  elementRange,
  localName,
  tagName,
  TOKEN,
  type XmlAttribute,
  type XmlSplice,
} from "../xml/index.ts";

export interface Theme {
  readonly fonts: ThemeFontScheme | null;
  readonly lang: ThemeFontLang;
  /** dk1, lt1, accent1 and the others, RRGGBB. */
  readonly colors: ReadonlyMap<string, string>;
}

export function themeOf(theme: Named | null, settings: Named | null): Theme {
  const read = readDeckTheme(theme);
  return {
    fonts: read?.fonts ?? null,
    lang: readThemeFontLang(settings),
    colors: read?.colors ?? new Map(),
  };
}

/** The slot of the colour scheme a colour's name leads to, in WordprocessingML's words and DrawingML's (17.18.97, 20.1.10.54). */
const SLOTS: Readonly<Record<string, string>> = {
  dark1: "dk1",
  light1: "lt1",
  dark2: "dk2",
  light2: "lt2",
  text1: "dk1",
  background1: "lt1",
  text2: "dk2",
  background2: "lt2",
  tx1: "dk1",
  bg1: "lt1",
  tx2: "dk2",
  bg2: "lt2",
  hyperlink: "hlink",
  followedHyperlink: "folHlink",
};
const slotOf = (name: string): string => SLOTS[name] ?? name;

/** DrawingML's names of the theme's fonts, "+mn-lt" the minor Latin one. */
const DRAWN_FONT = /^\+(mj|mn)-(lt|ea|cs)$/u;
const DRAWN: Readonly<Record<string, string>> = { mj: "major", mn: "minor", lt: "HAnsi", ea: "EastAsia", cs: "Bidi" };

/** `#RRGGBB` with a w:themeTint or w:themeShade, a hex byte: the lightness, up to white or down to black (17.3.2.6). */
export function shaded(hex: string, tint: string | undefined, shade: string | undefined): string {
  const share = Number.parseInt(shade ?? tint ?? "FF", 16) / 255;
  const [r = 0, g = 0, b = 0] = [0, 2, 4].map((at) => Number.parseInt(hex.slice(at, at + 2), 16) / 255);
  const [max, min] = [Math.max(r, g, b), Math.min(r, g, b)];
  const light = (max + min) / 2;
  const want = shade !== undefined ? light * share : light * share + (1 - share);
  const spread = max - min;
  const room = (l: number): number => 1 - Math.abs(2 * l - 1);
  const scale = spread === 0 || room(light) === 0 ? 0 : room(want) / room(light);
  const part = (c: number): string =>
    Math.round(Math.min(1, Math.max(0, want + (c - light) * scale)) * 255)
      .toString(16)
      .toUpperCase()
      .padStart(2, "0");
  return part(r) + part(g) + part(b);
}

const without = (n: Named, a: XmlAttribute): XmlSplice => {
  const name = n.t.source.lastIndexOf(a.name, a.valueStart);
  const from = /\s/u.test(n.t.source.charAt(name - 1)) ? name - 1 : name;
  return { from, to: a.valueEnd + 1, text: "" };
};
const valued = (a: XmlAttribute, text: string): XmlSplice => ({ from: a.valueStart, to: a.valueEnd, text });

/** w:rFonts' theme attributes, each with the attribute that names a face in its place. */
const FACES: Readonly<Record<string, string>> = {
  asciiTheme: "ascii",
  hAnsiTheme: "hAnsi",
  eastAsiaTheme: "eastAsia",
  cstheme: "cs",
};
/** A colour's attributes that lead to the theme. */
const COLOURS: readonly (readonly [link: string, tint: string, shade: string])[] = [
  ["themeColor", "themeTint", "themeShade"],
  ["themeFill", "themeFillTint", "themeFillShade"],
];
/** The attribute that holds the colour itself: a run's colour is its w:val, a border's or an underline's its w:color. */
export const colourAt = (element: string, link: string): string =>
  link === "themeFill" ? "fill" : element === "w:color" ? "val" : "color";

/** One file's theme beside the joined file's. */
export class Rethemed {
  private readonly own: Theme;
  private readonly joined: Theme;
  /** The two themes give every font and colour alike. */
  readonly same: boolean;

  constructor(own: Theme, joined: Theme) {
    this.own = own;
    this.joined = joined;
    const fonts = ["major", "minor"].flatMap((x) => ["HAnsi", "EastAsia", "Bidi"].map((y) => x + y));
    const slots = new Set([...own.colors.keys(), ...joined.colors.keys()]);
    this.same =
      fonts.every((f) => this.face(f) === null) && [...slots].every((s) => this.colour(s) === null);
  }

  /** The face a theme font has in the file, where the joined file's theme gives it another; else null. */
  face(name: string): string | null {
    const own = resolveThemeFont(this.own.fonts, this.own.lang, name);
    return own === null || own === resolveThemeFont(this.joined.fonts, this.joined.lang, name) ? null : own;
  }

  /** The same of a theme colour, RRGGBB. */
  colour(name: string): string | null {
    const slot = slotOf(name);
    const own = this.own.colors.get(slot);
    return own === undefined || own === this.joined.colors.get(slot) ? null : own;
  }

  /** The face or colour a theme name gives in the file, linked or not: what a look is compared by. */
  resolved(kind: "face" | "colour", name: string): string | null {
    return kind === "face"
      ? resolveThemeFont(this.own.fonts, this.own.lang, name)
      : (this.own.colors.get(slotOf(name)) ?? null);
  }

  /** The splices that write out what the joined theme would change in a part. */
  splices(n: Named): XmlSplice[] {
    const out: XmlSplice[] = [];
    if (this.same) return out;
    for (let i = 0; i < n.t.count; i++) {
      const name = n.name[i] ?? "";
      if (name === "w:rFonts") out.push(...this.faces(n, i));
      else if (name.endsWith(":schemeClr")) out.push(...this.scheme(n, i));
      else if (name === "a:latin" || name === "a:ea" || name === "a:cs") out.push(...this.drawnFace(n, i));
      else if (name.startsWith("w:")) out.push(...this.colours(n, i));
    }
    return out;
  }

  private faces(n: Named, i: number): XmlSplice[] {
    const all = attributesOf(n.t, i);
    return all.flatMap((a) => {
      const slot = FACES[localName(a.name)];
      const face = slot === undefined ? null : this.face(a.raw);
      if (slot === undefined || face === null) return [];
      const named = all.find((x) => localName(x.name) === slot);
      const prefix = a.name.slice(0, a.name.length - localName(a.name).length);
      const link = without(n, a);
      const now = ` ${prefix}${slot}="${face.replaceAll("&", "&amp;").replaceAll('"', "&quot;")}"`;
      return [{ ...link, text: now }, ...(named === undefined ? [] : [without(n, named)])];
    });
  }

  private colours(n: Named, i: number): XmlSplice[] {
    const all = attributesOf(n.t, i);
    const at = (local: string): XmlAttribute | undefined => all.find((a) => localName(a.name) === local);
    return COLOURS.flatMap(([link, tint, shade]) => {
      const own = colourAt(n.name[i] ?? "", link);
      const a = at(link);
      const hex = a === undefined ? null : this.colour(a.raw);
      if (a === undefined || hex === null) return [];
      const held = at(own);
      const now = shaded(hex, at(tint)?.raw, at(shade)?.raw);
      const gone = [a, at(tint), at(shade)].flatMap((x) => (x === undefined ? [] : [without(n, x)]));
      if (held === undefined) return [{ ...without(n, a), text: ` ${a.name.replace(link, own)}="${now}"` }, ...gone.slice(1)];
      return [...gone, ...(/^[0-9A-Fa-f]{6}$/u.test(held.raw) ? [] : [valued(held, now)])];
    });
  }

  /** A drawing's colour of the scheme as the colour itself, its shades and tints under it kept. */
  private scheme(n: Named, i: number): XmlSplice[] {
    const val = attributesOf(n.t, i).find((a) => localName(a.name) === "val");
    const hex = val === undefined ? null : this.colour(val.raw);
    if (val === undefined || hex === null) return [];
    const q = tagName(n.t, i);
    const own = q.replace("schemeClr", "srgbClr");
    const at = (token: number, skip: number): XmlSplice => {
      const from = (n.t.start[token] ?? 0) + skip;
      return { from, to: from + q.length, text: own };
    };
    const end = n.t.kind[i] === TOKEN.start ? [at(n.t.pair[i] ?? i, 2)] : [];
    return [at(i, 1), valued(val, hex), ...end];
  }

  private drawnFace(n: Named, i: number): XmlSplice[] {
    const a = attributesOf(n.t, i).find((x) => x.name === "typeface");
    const m = a === undefined ? null : DRAWN_FONT.exec(a.raw);
    const face = m === null ? null : this.face(`${DRAWN[m[1] ?? ""]}${DRAWN[m[2] ?? ""]}`);
    return a === undefined || face === null ? [] : [valued(a, face)];
  }
}

/** An element's whole range, for a splice that takes it out. */
export const goneAt = (n: Named, i: number): XmlSplice => ({ ...elementRange(n.t, i), text: "" });
