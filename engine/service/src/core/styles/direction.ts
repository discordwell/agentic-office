// Which way words run. Hebrew and Arabic letters, and those of a few scripts more, run from right to left; Word draws a
// paragraph of them so, from its right edge with its full stop at the left, only where the paragraph says it (w:bidi)
// and its words' runs do (w:rtl), and checks them in the language of w:lang's w:bidi.
import { languageSlot } from "./slots.ts";

/** The first letter of those scripts: a page asks this of every character several times, and most stand before it. */
const FIRST_LEFT = 0x0590;

/** A letter of a script written to the left, as Hebrew's and Arabic's are. */
export const runsLeft = (ch: string): boolean =>
  !(ch.length === 1 && ch.charCodeAt(0) < FIRST_LEFT) &&
  /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}]/u.test(ch) &&
  /\p{L}/u.test(ch);
const LETTER = /\p{L}/u;

/** How many letters of a text run to the left, and how many to the right. */
export function letterCounts(text: string): { readonly left: number; readonly right: number } {
  let [left, right] = [0, 0];
  for (const ch of text) {
    if (!LETTER.test(ch)) continue;
    if (runsLeft(ch)) left++;
    else right++;
  }
  return { left, right };
}

/** This share of a text's letters is most of them. */
const MOST = 2 / 3;

/**
 * Whether a paragraph of these words runs to the left: most of its letters do, or, where they are mixed, its first.
 * Null where it has no letter, as a time or a sum, which stands as the words round it do.
 */
export function runsToLeft(text: string): boolean | null {
  const { left, right } = letterCounts(text);
  const all = left + right;
  if (all === 0) return null;
  if (left >= MOST * all || right >= MOST * all) return left > right;
  return runsLeft([...text].find((ch) => LETTER.test(ch)) ?? "");
}

export const holdsLeft = (text: string): boolean => [...text].some(runsLeft);

/**
 * Whether words typed over a line that ran to the left turn it to the right: they run so, none that ran left is among
 * them, and one at least is new, so that a line some words were only taken out of, or put into, keeps its way.
 */
export function turnsRight(before: string, now: string): boolean {
  if (runsToLeft(before) !== true || runsToLeft(now) !== false || holdsLeft(now)) return false;
  const words = (t: string): string[] => t.match(/[\p{L}\p{M}]+/gu) ?? [];
  const had = new Set(words(before));
  return words(now).some((w) => !had.has(w));
}

/** Whether two in three of the letters of `texts` run to the left. */
function mostLeft(texts: readonly string[]): boolean {
  const { left, right } = letterCounts(texts.join(" "));
  return left > 0 && left >= MOST * (left + right);
}

/**
 * Whether a table whose first column stands at the right (`right`), or at the left, changes sides with the words of its
 * paragraphs: to the left where the last that ran so are gone from it, to the right where most run so now and did not
 * before, for a name or two is left in its own letters. So one written over in several goes turns with the last.
 */
export function tableTurns(right: boolean, before: readonly string[], now: readonly string[]): boolean {
  if (!right) return mostLeft(now) && !mostLeft(before);
  return before.some(holdsLeft) && !now.some(holdsLeft) && now.some((t) => runsToLeft(t) === false);
}

/** A part of a text whose words run one way, by its offsets. */
export interface Stretch {
  readonly from: number;
  readonly to: number;
  readonly left: boolean;
}

/**
 * A paragraph's text cut where its words change direction. `whole`: the paragraph runs to the left, and all of it does
 * but the words of other letters, each with the figures after it; else only the words that run left do.
 */
export function stretches(text: string, whole: boolean): Stretch[] {
  const out: Stretch[] = [];
  const put = (to: number, left: boolean): void => {
    const from = out.at(-1)?.to ?? 0;
    if (to > from) out.push({ from, to, left });
  };
  const chars = [...text.matchAll(/[\s\S]/gu)].map((m) => ({ ch: m[0], at: m.index }));
  const other = (ch: string): boolean => LETTER.test(ch) && runsLeft(ch) !== whole;
  const same = (ch: string): boolean => LETTER.test(ch) && runsLeft(ch) === whole;
  for (let k = 0; k < chars.length; k++) {
    const first = chars[k];
    if (first === undefined || !other(first.ch)) continue;
    let end = k;
    for (let j = k; j < chars.length && !same(chars[j]?.ch ?? ""); j++)
      if (other(chars[j]?.ch ?? "") || (whole && /\p{Nd}/u.test(chars[j]?.ch ?? ""))) end = j;
    // A point or a vowel sign goes with the letter before it.
    while (/\p{M}/u.test(chars[end + 1]?.ch ?? "")) end++;
    const last = chars[end] ?? first;
    put(first.at, whole);
    put(last.at + last.ch.length, !whole);
    k = end;
  }
  put(text.length, whole);
  return out;
}

const LANGUAGES: readonly (readonly [RegExp, string])[] = [
  [/\p{Script=Hebrew}/u, "he-IL"],
  [/\p{Script=Syriac}/u, "syr-SY"],
  [/\p{Script=Thaana}/u, "dv-MV"],
  [/[ٹڈڑںےۓ]/u, "ur-PK"],
  [/[پچژگ]/u, "fa-IR"],
  [/\p{Script=Arabic}/u, "ar-SA"],
];
/** The languages written in Arabic letters. */
const ARABIC = new Set(["ar", "fa", "ur", "ps", "sd", "ug", "ckb", "prs"]);
const spoken = (tag: string): string => tag.toLowerCase().split("-")[0] ?? "";

/**
 * The language to check words that run to the left in, by their letters; null where `now`, the one they are checked in,
 * is written in those letters, or where no language is known by them.
 */
export function leftLanguage(text: string, now: string | undefined): string | null {
  const tag = LANGUAGES.find(([letters]) => letters.test(text))?.[1];
  if (tag === undefined) return null;
  if (now === undefined || now === "" || languageSlot(now) !== "bidi") return tag;
  const alike = tag === "ar-SA" ? ARABIC.has(spoken(now)) : spoken(now) === spoken(tag);
  return alike || (tag === "he-IL" && spoken(now) === "yi") ? null : tag;
}
