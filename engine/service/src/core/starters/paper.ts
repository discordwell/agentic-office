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
