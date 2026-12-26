// Chinese, Japanese and Korean letters in a line: a full-width one is an em wide in any of their faces and a half-width
// one half an em, and a line of Chinese or Japanese breaks between any two letters, but before no mark that closes and
// after none that opens (kinsoku). Korean has spaces between its words, and a word of it stays whole as a Latin one does.
import type { Break, Glyph } from "./measure.ts";

/** Half-width forms: katakana and its marks, and Korean's single letters. */
const HALF = /[\uff61-\uffdc]/u;
/** A letter or a mark of Chinese or Japanese, which are written with no spaces between their words. */
export const UNSPACED: RegExp =
  /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Bopomofo}\u3000-\u303f\u30fb\u30fc\u3200-\u33ff\ufe30-\ufe4f\uff01-\uff60\uffe0-\uffe6]/u;
const HANGUL = /\p{Script=Hangul}/u;
/** What starts no line: marks that close, small kana and the signs that go on from the letter before them. */
const CLOSES =
  /[\p{Pe}\p{Pf}、。，．：；！？・･｡､,.:;!?%％‰°℃¢￠…‥ー々〻ゝゞヽヾ゛゜ﾞﾟｰぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶㇰ-ㇿｧ-ｯ]/u;
/** What ends no line: marks that open, and the signs before a figure. */
const OPENS = /[\p{Ps}\p{Pi}$£¥￥＄￡]/u;

/** The first letter of any of these scripts, one of Bopomofo's: the letters of most texts come before it. */
const FIRST = "\u02ea";

/** An East Asian letter's width in ems; null for any other character. */
export function letterEm(ch: string): number | null {
  if (ch < FIRST) return null;
  if (HALF.test(ch)) return 0.5;
  return UNSPACED.test(ch) || HANGUL.test(ch) ? 1 : null;
}

/** Whether a line may break between two characters that stand side by side because one is a Chinese or Japanese letter. */
function partsBetween(before: string, after: string): boolean {
  if (letterEm(before) === null && letterEm(after) === null) return false;
  if (CLOSES.test(after) || OPENS.test(before)) return false;
  return !HANGUL.test(before) && !HANGUL.test(after);
}

/** Faces whose kana are set narrower than an em, by what their names hold: MS PGothic, PMingLiU, Meiryo UI. */
const PROPORTIONAL = /^(?:ms |ｍｓ )[pｐ]|^pmingliu| ui(?: |$)|^hgp/u;

/** Whether a face sets some East Asian letters narrower than letterEm says, and none wider. */
export const setsNarrower = (face: string): boolean => PROPORTIONAL.test(face.trim().toLowerCase());

const held = (b: Break): boolean => b === "none" || b === "after";

/** A line's characters, `said` the letter of each, with a break let between its East Asian ones. */
export function parted(glyphs: readonly Glyph[], said: readonly string[]): readonly Glyph[] {
  if (!said.some((c) => letterEm(c) !== null)) return glyphs;
  return glyphs.map((g, k) => {
    const next = glyphs[k + 1];
    const parts = g.brk === "none" && next !== undefined && held(next.brk);
    return parts && partsBetween(said[k] ?? "", said[k + 1] ?? "") ? { ...g, brk: "between" } : g;
  });
}

/**
 * How many letters of Chinese or Japanese a column holds side by side at least: a line may part them anywhere, but a
 * column's name or a short word is so long, and set one letter under another it reads as a list of letters.
 */
const TOGETHER = 4;

/** The widest of the words of a paragraph's characters, or of TOGETHER letters of words with no spaces between them. */
export function widestWord(glyphs: readonly Glyph[]): number {
  let [widest, word, letters] = [0, 0, 0];
  for (const g of glyphs) {
    const drawn = held(g.brk) || g.brk === "between";
    word += drawn ? g.w : 0;
    widest = Math.max(widest, word);
    if (g.brk === "between") letters++;
    if (letters >= TOGETHER || (g.brk !== "none" && g.brk !== "between")) [word, letters] = [0, 0];
  }
  return widest;
}
