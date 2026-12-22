// The one judge of a text's language by its words: 11 languages that write in Latin letters, each by the small words
// its sentences hold.

/** Small words that a line of a language holds and that together tell it from the others here. */
const SMALL: Readonly<Record<string, string>> = {
  en: "the of and to in is for on with that by at are be from this it was will not or as",
  es: "el la los las de del que y en un una por con para se es no al lo su sus como más está son",
  pt: "o a os as de do da dos das que e em um uma por com para se é não ao no na nos nas são",
  fr: "le la les de des du que et en un une pour par avec dans se est pas au aux sur ce sont qui",
  it: "il la i gli le di del della dei che e in un una per con si è non al alla nel sono da",
  de: "der die das den dem des und in ein eine einen zu mit für auf ist nicht von im am sind wird",
  nl: "de het een van en in is voor op met dat te zijn niet aan om er bij door wordt",
  sv: "och att det en ett i på är av för med som till den inte om har från de ska",
  da: "og at det en et i på er af for med som til den ikke om har fra de skal",
  nb: "og at det en et i på er av for med som til den ikke om har fra de skal",
  pl: "w i z na do się nie jest o od po za przez dla oraz ze to są",
};
/** The languages a text's words are told by, as tags with no region. */
export const LANGUAGES: readonly string[] = Object.keys(SMALL);
/** Every language's small words, lower case: words that say nothing of what a text is about. */
export const SMALL_WORDS: ReadonlySet<string> = new Set(Object.values(SMALL).flatMap((w) => w.split(" ")));
const SETS = Object.entries(SMALL).map(([tag, words]) => [tag, new Set(words.split(" "))] as const);

/** Every language with how many of its small words are among `words`, the most first. */
const hitsIn = (words: readonly string[]): (readonly [string, number])[] =>
  SETS.map(([tag, set]) => [tag, words.filter((w) => set.has(w)).length] as const).sort(
    (a, b) => b[1] - a[1],
  );
const wordsOf = (text: string): readonly string[] => text.toLowerCase().match(/\p{L}+/gu) ?? [];

/** How many small words of each language here a text holds, the most first. */
export const smallWordHits = (text: string): readonly (readonly [string, number])[] => hitsIn(wordsOf(text));

/**
 * The language a text's words are plainly of, as a tag with no region; null where they are few, or as near to
 * another's: at least `least` small words, one word in 7, and a half more than the next language has.
 */
export function languageOfWords(text: string, least = 4): string | null {
  const words = wordsOf(text);
  const [first, second] = hitsIn(words);
  if (first === undefined || second === undefined) return null;
  return first[1] >= least && first[1] * 7 >= words.length && first[1] * 2 >= second[1] * 3
    ? first[0]
    : null;
}

/**
 * Whether a line can be of language `tag`, for lines beside it that plainly are: it holds two of its small words or
 * more, one word in 7, and no language here has more of its own.
 */
export function leansTo(text: string, tag: string): boolean {
  const words = wordsOf(text);
  const hits = hitsIn(words);
  const own = hits.find(([t]) => t === tag)?.[1] ?? 0;
  return own >= 2 && own * 7 >= words.length && own === hits[0]?.[1];
}

/**
 * The language a text's sentences are plainly of, as languageOfWords tells it; null for a list of names or titles, as
 * "Camino de los Olivos": sentences hold three small words or more, and write one other word in 4 small, one in 6 in
 * German, whose nouns are capitals.
 */
export function languageOfProse(text: string): string | null {
  const tag = languageOfWords(text);
  const small = SETS.find(([t]) => t === tag)?.[1];
  if (tag === null || small === undefined) return null;
  const words = text.match(/\p{L}+/gu) ?? [];
  const used = new Set(words.map((w) => w.toLowerCase()).filter((w) => small.has(w)));
  const others = words.filter((w) => !small.has(w.toLowerCase()));
  const lower = others.filter((w) => /^\p{Ll}/u.test(w)).length;
  return used.size >= 3 && lower * (tag === "de" ? 6 : 4) >= others.length ? tag : null;
}
