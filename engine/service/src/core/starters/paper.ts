// The paper a new document takes from its language or its words: US Letter in the countries that print on it, A4 in
// every other.
import type { NewPage } from "@agentic-office/contracts";

/** The territories whose paper is US Letter (Unicode CLDR, supplemental measurementData, paperSize US-Letter). */
const LETTER: ReadonlySet<string> = new Set(
  "BZ CA CL CO CR GT MX NI PA PH PR SV US VE".split(" "),
);

/** The paper of a language tag's country, or of the country its language is most spoken in; null for English alone. */
export function paperOfLanguage(tag: string): NewPage | null {
  let locale: Intl.Locale;
  try {
    locale = new Intl.Locale(tag);
  } catch {
    return null;
  }
  if (locale.region === undefined && locale.language === "en") return null;
  const region = locale.region ?? locale.maximize().region;
  if (region === undefined) return null;
  return LETTER.has(region) ? "letter" : "a4";
}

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
const SETS = Object.entries(SMALL).map(([tag, words]) => [tag, new Set(words.split(" "))] as const);

/**
 * The language a text's words are plainly of, as a tag with no region; null where they are few, or as near to
 * another's: at least 4 small words, one word in 7, and a half more than the next language has.
 */
export function languageOfWords(text: string): string | null {
  const words = text.toLowerCase().match(/\p{L}+/gu) ?? [];
  const hits = SETS.map(([tag, set]) => [tag, words.filter((w) => set.has(w)).length] as const).sort(
    (a, b) => b[1] - a[1],
  );
  const [first, second] = [hits[0], hits[1]];
  if (first === undefined || second === undefined) return null;
  return first[1] >= 4 && first[1] * 7 >= words.length && first[1] * 2 >= second[1] * 3
    ? first[0]
    : null;
}

/** A language with the country most of its speakers live in, "es-ES" for "es", as Word names one. */
export function countried(tag: string): string {
  const { language, region } = new Intl.Locale(tag).maximize();
  return region === undefined ? language : `${language}-${region}`;
}

/** Whether most of a text's letters are of another script than Latin; no country whose paper is Letter writes so. */
export function otherScript(text: string): boolean {
  const letters = text.match(/\p{L}/gu) ?? [];
  return letters.length >= 8 && letters.filter((c) => !/\p{Script=Latin}/u.test(c)).length * 2 > letters.length;
}

/** Words that Britain and most countries that write English spell one way, and the American spelling of each. */
const BRITISH =
  /\b(?:colours?|favourites?|neighbours?|harbours?|labour|honours?|centres?|metres?|litres?|kilometres?|theatres?|fibres?|grey|cheques?|tyres?|kerbs?|programmes?|catalogues?|jewellery|aluminium|enrolments?|instalments?|maths|postcodes?|organis(?:e|ed|er|ers|ing|ation|ations))\b/giu;
const AMERICAN =
  /\b(?:colors?|favorites?|neighbors?|harbors?|labor|honors?|centers?|meters?|liters?|kilometers?|theaters?|fibers?|gray|tires|curbs?|jewelry|aluminum|enrollments?|installments?|zip codes?|organiz(?:e|ed|er|ers|ing|ation|ations))\b/giu;

/** Whose English a text is spelled in, by its words that differ; null where none do, or as many each way. */
export function spelling(text: string): "British" | "American" | null {
  const [british, american] = [text.match(BRITISH)?.length ?? 0, text.match(AMERICAN)?.length ?? 0];
  return british === american ? null : british > american ? "British" : "American";
}
