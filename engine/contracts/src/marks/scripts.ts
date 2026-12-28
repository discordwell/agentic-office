// Which of its typefaces a text is drawn in. Word gives a run one for Latin letters and every sign no other takes, one
// for East Asian letters and one for complex scripts, as Arabic, Hebrew and Thai (ECMA-376 Part 1, 17.3.2.26), so a
// look names one typeface for all of its words, or one for each script they are written in.
import type { RunLook } from "../projection.ts";

export const SCRIPTS = ["latin", "eastAsia", "complex"] as const;
export type Script = (typeof SCRIPTS)[number];

const EAST =
  "\\u1100-\\u11FF\\u2E80-\\u2FFF\\u3001-\\uA4CF\\uA960-\\uA97F\\uAC00-\\uD7FF\\uF900-\\uFAFF\\uFE30-\\uFE6F\\uFF00-\\uFFEF\\u{1B000}-\\u{1B16F}\\u{20000}-\\u{3FFFF}";
const COMPLEX = "\\u0590-\\u109F\\u1780-\\u17FF\\uFB1D-\\uFDFF\\uFE70-\\uFEFE";
/** Signs of Latin and East Asian texts alike, as curly quotes: w:hint says whether they take the East Asian typeface. */
const EITHER =
  "\\u00A1\\u00A4\\u00A7\\u00A8\\u00AA\\u00AD\\u00AF-\\u00B4\\u00B6-\\u00BA\\u00BC-\\u00BF\\u00D7\\u00F7\\u02B0-\\u04FF\\u2000-\\u2BFF\\uE000-\\uF8FF";
const IN_EAST = new RegExp(`[${EAST}]`, "u");
const IN_COMPLEX = new RegExp(`[${COMPLEX}]`, "u");
const IN_EITHER = new RegExp(`(?!\\s)[${EITHER}]`, "u");
const IN_LATIN = new RegExp(`[^\\s${EAST}${COMPLEX}]`, "u");
const IN_LATIN_ALONE = new RegExp(`[^\\s${EAST}${COMPLEX}${EITHER}]`, "u");

/** The stops, brackets and marks of a keyboard, which Korean words take from the Latin typeface too. */
const MARKS = "\\u0021-\\u002F\\u003A-\\u0040\\u005B-\\u0060\\u007B-\\u007E";
const LETTERS: Readonly<Record<Script, RegExp>> = {
  latin: new RegExp(`[^\\s${EAST}${COMPLEX}${EITHER}${MARKS}]`, "gu"),
  eastAsia: new RegExp(`[${EAST}]`, "gu"),
  complex: new RegExp(`[${COMPLEX}]`, "gu"),
};

/** What a run says of its typefaces beside their names. */
export interface Drawn {
  /** w:hint: signs that stand in Latin and East Asian texts alike take the East Asian typeface. */
  readonly hint?: "eastAsia";
  /** w:cs or w:rtl: every letter takes the complex scripts' typeface. */
  readonly complex?: boolean;
}

/** The scripts whose typefaces draw `text`, in SCRIPTS' order; a text of spaces alone is Latin. */
export function scriptsIn(text: string, drawn: Drawn = {}): Script[] {
  if (drawn.complex === true) return ["complex"];
  const hinted = drawn.hint === "eastAsia";
  const eastAsia = IN_EAST.test(text) || (hinted && IN_EITHER.test(text));
  const complex = IN_COMPLEX.test(text);
  const latin = (hinted ? IN_LATIN_ALONE : IN_LATIN).test(text) || !(eastAsia || complex);
  return SCRIPTS.filter((s) => (s === "latin" ? latin : s === "eastAsia" ? eastAsia : complex));
}

/** How many letters of a script a text holds, figures with Latin ones; stops and signs, which any text has, left out. */
export const lettersIn = (text: string, script: Script): number => text.match(LETTERS[script])?.length ?? 0;

/** The scripts whose letters a folder's text holds; none for spaces, stops and signs alone. */
export const scriptsShown = (text: string): Script[] => SCRIPTS.filter((s) => text.search(LETTERS[s]) >= 0);

/**
 * The scripts whose typefaces a run's look tells: those its letters are written in, else those its stops and signs are
 * drawn in.
 */
export function scriptsTold(text: string, drawn: Drawn = {}): Script[] {
  const shown = drawn.complex === true ? [] : scriptsShown(text);
  return shown.length === 0 ? scriptsIn(text, drawn) : shown;
}

/** The typeface a look gives letters of a script: the one it names for them, else the one it names for all. */
export const faceIn = (look: RunLook | undefined, script: Script): string | undefined =>
  look?.[script] ?? look?.font;

/** Typefaces a look or a format names for one script's letters alone; null: none of its own. */
export type ScriptFonts = Readonly<Partial<Record<Script, string | null>>>;

/** Two typefaces of one name, in any case; none is alike none. */
export const sameFace = (a: string | null | undefined, b: string | null | undefined): boolean =>
  (a ?? "").toLowerCase() === (b ?? "").toLowerCase();

/**
 * A look's typefaces for letters of `scripts`, `of` giving each script's: one name for all where they share it, else
 * each script's by itself, none where it gives none.
 */
export function facesNamed(
  scripts: readonly Script[],
  of: (script: Script) => string | undefined,
): Pick<RunLook, "font" | Script> {
  const names = scripts.map(of);
  const [first] = names;
  if (first !== undefined && names.every((n) => sameFace(n, first))) return { font: first };
  return Object.fromEntries(scripts.flatMap((s, i) => (names[i] === undefined ? [] : [[s, names[i]]])));
}

/** The typefaces a look names, as a format asks for them; nothing where it names none. */
export function fontsAsked(look: RunLook): { readonly font?: string; readonly fonts?: ScriptFonts } {
  const own = SCRIPTS.flatMap((s) => (look[s] === undefined ? [] : [[s, look[s]] as const]));
  return {
    ...(look.font === undefined ? {} : { font: look.font }),
    ...(own.length === 0 ? {} : { fonts: Object.fromEntries(own) }),
  };
}

/** `inner` laid over `outer`: a typeface it names for all of its words takes the place of every one named around it. */
export function overLook(outer: RunLook, inner: RunLook | undefined): RunLook {
  if (inner?.font === undefined) return { ...outer, ...inner };
  const { latin: _latin, eastAsia: _east, complex: _complex, ...rest } = outer;
  return { ...rest, ...inner };
}
