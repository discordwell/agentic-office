// The faces a drawing put in place of those its source's words are set in. Each face the words name is judged by the
// words themselves: they are looked for among the letters the drawing holds, and the font those are drawn in is what
// drew the face. A face no drawn word is set in, a theme's or an unused style's, is not named. Only Latin, Greek and
// Cyrillic letters and digits are judged: another script is drawn with a face of its own whatever the file names.
import { hasWidthsOf } from "../core/fit/index.ts";
import type { DrawFont } from "../core/pdf/fill/fonts.ts";
import { lettersOf, type ReadPage } from "./pages-read.ts";

export interface FaceSwap {
  /** The face the file names. */
  readonly named: string;
  /** The face that drew it. */
  readonly drawnWith: string;
  /** The font that drew it has the named face's widths, as read from the PDF: lines end where they would. */
  readonly sameWidths: boolean;
}

/** Words of the source and the face they are set in. */
export interface FaceText {
  readonly face: string;
  readonly text: string;
}

const JUDGED = /[\p{Script=Latin}\p{Script=Greek}\p{Script=Cyrillic}0-9]/u;
/** The words looked for together: few enough that some stand on one page, enough to stand in one place. */
const WORDS = 8;
/** The texts of a face looked for, its longest. */
const SAMPLE = 40;

/** A face's name as two spellings of it compare: a PDF's "TimesNewRomanPSMT" is "Times New Roman". */
const key = (name: string): string =>
  name
    .replace(/[\s_-]+/gu, "")
    .replace(/(?:PS)?(?:MT)?$/u, "")
    .toLowerCase();

/** A PDF's font name without a subset's tag or a style: "BAAAAA+Carlito-Bold" is "Carlito". */
const plain = (font: string): string =>
  font
    .replace(/^[A-Z]{6}\+/u, "")
    .replace(/[-,](?:Regular|Bold|Italic|BoldItalic|Oblique|BoldOblique)(?=(?:MT)?$)/u, "");

/** A PDF's font name as a reader writes it: "LiberationSans" is "Liberation Sans", "DejaVuSans" "DejaVu Sans". */
const shown = (name: string): string =>
  name
    .replace(/([a-z])([A-Z])/gu, "$1 $2")
    .replace(/\bDeja Vu\b/u, "DejaVu");

/** The one most of the letters weigh for. */
function most(weights: ReadonlyMap<string, number>): string | undefined {
  return [...weights].sort((a, b) => b[1] - a[1])[0]?.[0];
}

const weigh = (weights: Map<string, number>, name: string, by: number): void => {
  weights.set(name, (weights.get(name) ?? 0) + by);
};

/** The font most of the letters from `at` on are drawn in. */
function fontAt({ drawn, fonts }: ReadPage, at: number, length: number): string | undefined {
  const weights = new Map<string, number>();
  for (let i = at; i < at + length; i++) if (JUDGED.test(drawn[i] ?? "")) weigh(weights, plain(fonts[i] ?? ""), 1);
  return most(weights);
}

/**
 * The font that drew a text: of the places its letters stand in, those that are a text of their own where there are
 * any, as a title's words may stand in a sentence too; none where those places were not all drawn in one font.
 */
function fontOf(letters: string, pages: readonly ReadPage[]): string | undefined {
  const whole = new Set<string | undefined>();
  const within = new Set<string | undefined>();
  const size = letters.length;
  for (const page of pages) {
    const ends = (at: number): boolean => at === page.drawn.length || page.starts.has(at);
    for (let at = page.drawn.indexOf(letters); at >= 0; at = page.drawn.indexOf(letters, at + 1))
      (page.starts.has(at) && ends(at + size) ? whole : within).add(fontAt(page, at, size));
  }
  const fonts = whole.size > 0 ? whole : within;
  return fonts.size === 1 ? [...fonts][0] : undefined;
}

/** Each face's texts as letters, a few words each, the longest ones. */
function samples(used: readonly FaceText[]): Map<string, string[]> {
  const all = new Map<string, Set<string>>();
  for (const { face, text } of used) {
    if (face === "" || face.startsWith("+")) continue;
    const words = text.split(/\s+/u);
    const of = all.get(face) ?? new Set();
    for (let i = 0; i < words.length; i += WORDS) {
      const letters = lettersOf(words.slice(i, i + WORDS).join(""));
      if (JUDGED.test(letters)) of.add(letters);
    }
    all.set(face, of);
  }
  return new Map(
    [...all].map(([face, of]) => [face, [...of].sort((a, b) => b.length - a.length).slice(0, SAMPLE)]),
  );
}

/** Each face the words are set in that another face drew, in the order the source first uses them. */
export function faceSwaps(used: readonly FaceText[], pages: readonly ReadPage[]): FaceSwap[] {
  return [...samples(used)].flatMap(([named, texts]) => {
    const weights = new Map<string, number>();
    for (const letters of texts) {
      const font = fontOf(letters, pages);
      if (font !== undefined) weigh(weights, font, letters.length);
    }
    const by = most(weights);
    if (by === undefined || by === "" || key(by) === key(named)) return [];
    const fonts = new Set(pages.flatMap((p) => p.held.filter((f) => plain(f.baseFont) === by)));
    const sameWidths = fonts.size > 0 && [...fonts].every((f) => hasWidthsOf(f, named));
    return [{ named, drawnWith: shown(by), sameWidths }];
  });
}

/** A face of a file's words that its drawing holds neither by name nor in a font of its widths. */
export interface FaceOff {
  readonly named: string;
  /** The one font of the drawing no face of the file accounts for; null where there are several. */
  readonly drawnWith: string | null;
  /** The share of the file's letters set in it. */
  readonly share: number;
}

/** A face that sets fewer of a file's letters is a word or two. */
const LEAST = 0.01;
/** A converter's font for signs alone. */
const SIGNS = /symbol|dingbats|emoji/iu;

/** Those faces by the fonts a drawing holds, the most used first; none for a drawing that states no font's widths. */
export function facesOff(used: readonly FaceText[]): (held: readonly DrawFont[]) => FaceOff[] {
  const letters = new Map<string, number>();
  for (const { face, text } of used)
    weigh(letters, face, [...text].filter((c) => JUDGED.test(c)).length);
  const all = [...letters.values()].reduce((a, b) => a + b, 0);
  const faces = [...letters].filter(([face, n]) => face !== "" && !face.startsWith("+") && n > 0);
  return (held) => (held.length === 0 ? [] : offIn(faces, all, held));
}

/** `faces`: how many letters each sets, of `all`. */
function offIn(faces: readonly (readonly [string, number])[], all: number, held: readonly DrawFont[]): FaceOff[] {
  const draws = (f: DrawFont, face: string): boolean =>
    key(plain(f.baseFont)) === key(face) || hasWidthsOf(f, face);
  const others = new Set(
    held
      .filter((f) => !faces.some(([face]) => draws(f, face)))
      .map((f) => shown(plain(f.baseFont)))
      .filter((n) => n !== "" && !SIGNS.test(n)),
  );
  const by = others.size === 1 ? ([...others][0] ?? null) : null;
  return faces
    .filter(([face, n]) => n >= LEAST * all && !held.some((f) => draws(f, face)))
    .sort((a, b) => b[1] - a[1])
    .map(([named, n]) => ({ named, drawnWith: by, share: n / all }));
}
