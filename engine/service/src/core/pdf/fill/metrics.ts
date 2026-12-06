// Widths of the standard 14 fonts a field's /DA may name without /Widths, in thousandths of the size: Adobe's Core14
// AFM files for Helvetica, Helvetica-Bold and Times-Roman, characters 32 to 126, and Helvetica's other Latin glyphs.
// An accented letter is as wide as its letter, an accented i as the dotless i; Courier is 600 throughout. Arial is
// Helvetica's metric twin. A character these tables lack takes the family's 500, an inference that moves only where
// a line is placed, never what it says.

const HELVETICA = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556,
  556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667,
  611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667,
  667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500,
  222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];
const HELVETICA_BOLD = [
  278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556,
  556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667,
  611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667,
  667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556,
  278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584,
];
const TIMES = [
  250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278, 500, 500, 500,
  500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444, 921, 722, 667, 667, 722, 611,
  556, 722, 722, 333, 389, 722, 611, 889, 722, 722, 556, 722, 667, 556, 611, 722, 722, 944, 722,
  722, 611, 333, 278, 333, 469, 500, 333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500,
  278, 778, 500, 500, 500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541,
];
const HELVETICA_OTHER: Readonly<Record<string, number>> = {
  "¡": 333,
  "¢": 556,
  "£": 556,
  "¤": 556,
  "¥": 556,
  "¦": 260,
  "§": 556,
  "¨": 333,
  "©": 737,
  ª: 370,
  "«": 556,
  "¬": 584,
  "­": 333,
  "®": 737,
  "¯": 333,
  "°": 400,
  "±": 584,
  "²": 333,
  "³": 333,
  "´": 333,
  µ: 556,
  "¶": 537,
  "·": 278,
  "¸": 333,
  "¹": 333,
  º: 365,
  "»": 556,
  "¼": 834,
  "½": 834,
  "¾": 834,
  "¿": 611,
  Æ: 1000,
  Ð: 722,
  "×": 584,
  Ø: 778,
  Þ: 667,
  ß: 611,
  æ: 889,
  ð: 556,
  "÷": 584,
  ø: 611,
  þ: 556,
  "€": 556,
  "‚": 222,
  ƒ: 556,
  "„": 333,
  "…": 1000,
  "†": 556,
  "‡": 556,
  ˆ: 333,
  "‰": 1000,
  Œ: 1000,
  "‘": 222,
  "’": 222,
  "“": 333,
  "”": 333,
  "•": 350,
  "–": 556,
  "—": 1000,
  "˜": 333,
  "™": 1000,
  "›": 333,
  "‹": 333,
  œ: 944,
  ı: 278,
  Ł: 556,
  ł: 222,
  " ": 278,
};

export type Family = "helvetica" | "helvetica-bold" | "times" | "courier";

/** The standard family a font's base name falls in, or null for a font these tables do not hold. */
export function familyOf(baseFont: string): Family | null {
  const name = baseFont.replace(/^[A-Z]{6}\+/u, "");
  if (/^(Cour|Courier)/iu.test(name)) return "courier";
  if (/^(TiRo|Times|TimesNewRoman)/iu.test(name)) return "times";
  if (/^(Helv|Helvetica|Arial|ArialMT)/iu.test(name))
    return /Bold|HeBo|Black/iu.test(name) ? "helvetica-bold" : "helvetica";
  if (/^HeBo$/u.test(name)) return "helvetica-bold";
  return null;
}

const TABLES: Readonly<Record<Exclude<Family, "courier">, readonly number[]>> = {
  helvetica: HELVETICA,
  "helvetica-bold": HELVETICA_BOLD,
  times: TIMES,
};

/** One character's width in thousandths of the size. */
export function standardWidth(family: Family, ch: string): number {
  if (family === "courier") return 600;
  const table = TABLES[family];
  const code = ch.charCodeAt(0);
  if (ch.length === 1 && code >= 32 && code <= 126) return table[code - 32] ?? 500;
  const base = ch.normalize("NFD")[0] ?? "";
  if (base !== ch && /^[A-Za-z]$/u.test(base))
    return base === "i" ? 278 : (table[base.charCodeAt(0) - 32] ?? 500);
  const other = HELVETICA_OTHER[ch];
  return family === "times" || other === undefined ? 500 : other;
}

/** A family's ascent and descent, in thousandths. */
export const STANDARD_EXTENT: Readonly<
  Record<Family, { readonly ascent: number; readonly descent: number }>
> = {
  helvetica: { ascent: 718, descent: -207 },
  "helvetica-bold": { ascent: 718, descent: -207 },
  times: { ascent: 683, descent: -217 },
  courier: { ascent: 629, descent: -157 },
};
