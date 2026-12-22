// The letters of a line put on a page, by what sets them: those of Chinese, Japanese and Korean, which one font holds
// most often and Latin's not, and all others. And where a line of them may break, and whose shapes of the shared
// characters a reader expects.

/** Whose Chinese characters: mainland China's, Taiwan's and Hong Kong's, Japan's, Korea's. */
export type Region = "sc" | "tc" | "jp" | "kr";
/** Letters as fonts hold them: those of the East, and the rest. */
export type Class = "wide" | "plain";

const WIDE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}\u3000-\u303f\u30fb\u30fc\uff00-\uffef]/u;
export const isWide = (ch: string): boolean => WIDE.test(ch);

/** Letters a font's table of characters alone does not set right: joined, turned, stacked or written to the left. */
const SHAPED = /(?![\p{Script=Latin}\p{Script=Greek}\p{Script=Cyrillic}\p{Script=Armenian}\p{Script=Georgian}\p{Script=Common}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}])[\p{L}\p{M}]|\p{M}|[\u200d\u2066-\u2069\u202a-\u202e]/u;

/** A text as it is set: its accents in one with their letters, its blanks single, no sign that prints nothing. */
export const settable = (text: string): string =>
  text.normalize("NFC").replace(/[\ufe00-\ufe0f\u00ad\u200b\ufeff]/gu, "").replace(/\s+/gu, " ").trim();

/** The letters of a text ao cannot set one after another. */
export const shaped = (text: string): string[] => [...new Set([...text].filter((ch) => SHAPED.test(ch)))];

/** No line starts with these, and none ends with those. */
const CLOSING = /[、。，．・：；？！ー々ゝゞ）〕］｝〉》」』】〟’”%)\]},.:;?!…‥]/u;
const OPENING = /[（〔［｛〈《「『【〝‘“([{]/u;

/** Characters Unicode gives no letter to: a font that draws one draws a sign that it lacks it. */
export const unassigned = (ch: string): boolean => /[\p{Cn}\p{Cc}\p{Cs}]/u.test(ch);

/** Where a line may end, as places in the text's letters: after a blank or a hyphen, and between two wide letters. */
export function breaks(letters: readonly string[]): Set<number> {
  const out = new Set<number>();
  for (let k = 1; k < letters.length; k++) {
    const [a, b] = [letters[k - 1] ?? "", letters[k] ?? ""];
    if (b === " ") continue;
    if (a === " " || (a === "-" && /\p{L}/u.test(b) && /\p{L}/u.test(letters[k - 2] ?? ""))) out.add(k);
    else if ((isWide(a) || isWide(b)) && !CLOSING.test(b) && !OPENING.test(a)) out.add(k);
  }
  return out;
}

/** Characters written one way on the mainland and another in Taiwan and Hong Kong, in pairs. */
const PAIRS =
  "录錄国國说說会會时時个個们們这這来來对對发發经經过過还還进進问問间間关關开開长長东東车車书書见見学學业業产產动動务務应應实實现現点點电電话話语語读讀请請谢謝页頁题題标標总總结結论論级級编編号號数數据據档檔图圖议議员員为為从從与與价價";

/** Whose characters a text is written with; `near`: the words round it and what the file says of itself. */
export function regionOf(text: string, near: string, language: string | null): Region {
  const told = (s: string): Region | null => {
    if (/[\p{Script=Hiragana}\p{Script=Katakana}]/u.test(s)) return "jp";
    if (/\p{Script=Hangul}/u.test(s)) return "kr";
    const pairs = [...PAIRS];
    const count = (odd: number): number => [...s].filter((ch) => pairs.indexOf(ch) % 2 === odd && pairs.includes(ch)).length;
    const [simple, full] = [count(0), count(1)];
    return simple === full ? null : simple > full ? "sc" : "tc";
  };
  const lang = (language ?? "").toLowerCase();
  const said = /^ja/u.test(lang)
    ? "jp"
    : /^ko/u.test(lang)
      ? "kr"
      : /^zh.*(?:tw|hk|mo|hant)/u.test(lang)
        ? "tc"
        : /^zh/u.test(lang)
          ? "sc"
          : null;
  return told(text) ?? said ?? told(near) ?? "sc";
}
