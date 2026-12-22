// The typefaces of a line's words, one for each script they are written in (contracts marks/scripts.ts): the ones its
// [ ] names, a word's against them, and a style's taken off. Words in one script name one typeface, and so do words in
// several that share it.
import type { InlineToken, RunLook } from "@agentic-office/contracts";
import type { LineFaces } from "@agentic-office/contracts/folder";
import {
  faceIn,
  facesNamed,
  fontsAsked,
  lettersIn,
  sameFace,
  SCRIPTS,
  scriptsShown,
  type Script,
} from "@agentic-office/contracts/marks";

export type Fonts = Pick<RunLook, "font" | Script>;
export type Word = { readonly text: string; readonly look: RunLook; readonly n: number };
type Texts = readonly (readonly InlineToken[])[];

/** Each text of a line, a link's words included, its look, and how many characters it shows. */
export const wordsIn = (texts: Texts): Word[] =>
  texts.flatMap((tokens) =>
    tokens.flatMap((t): Word[] => {
      if (t.t === "link") return wordsIn([t.children]);
      if (t.t !== "text") return [];
      return [{ text: t.text, look: t.look ?? {}, n: t.text.replace(/\s/gu, "").length }];
    }),
  );

/** The scripts a line's words are written in: Latin where it has none. */
export function scriptsUsed(words: readonly Word[]): readonly Script[] {
  const used = new Set(words.flatMap((w) => scriptsShown(w.text)));
  return used.size === 0 ? ["latin"] : SCRIPTS.filter((s) => used.has(s));
}

/** Whether a look names a typeface. */
export const namesFont = (l: RunLook): boolean => Object.keys(fontsAsked(l)).length > 0;
/** A look without its typefaces, and its typefaces alone. */
export function parted(l: RunLook): { readonly rest: RunLook; readonly fonts: Fonts } {
  const { font, latin, eastAsia, complex, ...rest } = l;
  const fonts = Object.entries({ font, latin, eastAsia, complex }).filter(([, v]) => v !== undefined);
  return { rest, fonts: Object.fromEntries(fonts) };
}

/** Two looks' typefaces alike for letters of every one of `scripts`. */
export const alikeIn = (a: RunLook, b: RunLook, scripts: readonly Script[]): boolean =>
  scripts.every((s) => sameFace(faceIn(a, s), faceIn(b, s)));

/** The typeface most letters of `script` show among `words`; undefined where that is their style's. */
function mostFont(words: readonly Word[], script: Script): string | undefined {
  const by = new Map<string, { font: string | undefined; n: number }>();
  for (const w of words) {
    const font = faceIn(w.look, script);
    const key = (font ?? "").toLowerCase();
    by.set(key, { font, n: (by.get(key)?.n ?? 0) + lettersIn(w.text, script) });
  }
  return [...by.values()].sort((a, b) => b.n - a.n)[0]?.font;
}

/**
 * The typefaces most of `words` show: the one of the script they have most letters of, then of each other script the
 * one its letters have in runs that show the first, since one run names a typeface for each. A script that no such run
 * holds is left to the spans of the words that do.
 */
export function mostFonts(words: readonly Word[]): Fonts {
  const count = (s: Script): number => words.reduce((n, w) => n + lettersIn(w.text, s), 0);
  const order = [...scriptsUsed(words)].sort((a, b) => count(b) - count(a));
  const out = new Map<Script, string | undefined>();
  let near = words;
  for (const s of order) {
    const holds = (w: Word): boolean => lettersIn(w.text, s) > 0;
    if (!near.some(holds)) continue;
    const font = mostFont(near.filter(holds), s);
    out.set(s, font);
    near = near.filter((w) => !holds(w) || sameFace(faceIn(w.look, s), font));
  }
  return facesNamed(
    SCRIPTS.filter((s) => out.has(s)),
    (s) => out.get(s),
  );
}

/** What `of` gives letters of `scripts` where `base` gives another: one typeface for all, else each that differs. */
function against(
  scripts: readonly Script[],
  of: (s: Script) => string | undefined,
  base: (s: Script) => string | undefined,
): Fonts {
  const other = scripts.filter((s) => of(s) !== undefined && !sameFace(of(s), base(s)));
  if (other.length === 0) return {};
  const all = facesNamed(scripts, of);
  return all.font === undefined ? Object.fromEntries(other.map((s) => [s, of(s)])) : all;
}

/**
 * The scripts of `text` whose typefaces a line with words in `used` tells of. Spaces and signs of Latin and East Asian
 * texts alike are drawn in either's: nothing is told of them where the line has no Latin word, or where they show the
 * typeface of either in it.
 */
export function toldBeside(text: string, look: RunLook, f: LineFaces): readonly Script[] {
  const shown = scriptsShown(text);
  if (shown.length > 0) return shown;
  const used = f.scripts ?? ["latin"];
  const alike = (s: Script): boolean => sameFace(shownIn(look, f.style, s), shownIn(f.own, f.style, s));
  return !used.includes("latin") || (used.includes("eastAsia") && (["latin", "eastAsia"] as const).some(alike))
    ? []
    : ["latin"];
}
const shownIn = (look: RunLook, style: RunLook, s: Script): string | undefined =>
  faceIn(look, s) ?? faceIn(style, s);

/** The typefaces a text's words name beside their line's own, a style's where neither names one. */
export const spanFonts = (look: RunLook, { own, style }: LineFaces, scripts: readonly Script[]): Fonts =>
  against(
    scripts,
    (s) => shownIn(look, style, s),
    (s) => shownIn(own, style, s),
  );

/** The one typeface letters of `scripts` show, or none where they show several. */
export const oneFont = (look: RunLook, style: RunLook, scripts: readonly Script[]): string | undefined =>
  scripts.length === 0 ? undefined : facesNamed(scripts, (s) => shownIn(look, style, s)).font;

/** The scripts a text shows, Latin for one of no letters. */
const lettered = (text: string): readonly Script[] => {
  const shown = scriptsShown(text);
  return shown.length === 0 ? ["latin"] : shown;
};

/**
 * A look's typefaces less those its style gives. `text`: the words that have it, whose letters' alone count: with the
 * style's in every one, the look names none.
 */
export function plainFonts(look: RunLook, style: RunLook, text?: string): Fonts {
  if (!namesFont(look)) return {};
  const same = (s: Script): boolean => {
    const f = faceIn(look, s);
    return f === undefined || sameFace(f, faceIn(style, s));
  };
  if (text !== undefined && lettered(text).every(same)) return {};
  const named = SCRIPTS.filter((s) => look[s] !== undefined || style[s] !== undefined);
  const scripts: readonly Script[] = named.length === 0 ? ["latin"] : named;
  return against(
    scripts,
    (s) => faceIn(look, s),
    (s) => faceIn(style, s),
  );
}
