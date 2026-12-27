// Small words and endings that no longer fit the word beside them, once a replacement or a new number changed that one:
// "a owner" where "a grower" stood, "a £80 fee", "the 3nd meeting", "1 boats". Read in the new lines alone, in English
// words, and only where no reader takes them otherwise.

/** Words by which a text is English, and those by which it is not. */
const ENGLISH = /(?<!\p{L})(?:the|and|with|from|this|that|has|have|are|must|should|of|for|may|they|their|your|which|when|than|were|been|each|every|not|into|about)(?!\p{L})/iu;
const FOREIGN = /(?<!\p{L})(?:der|das|und|ist|mit|le|les|des|est|et|une|los|las|una|por|che|della|di|du|que|uma|não|para|pour|dans|avec|het|een|og|och|som|az|és)(?!\p{L})/iu;
const isEnglish = (text: string): boolean => ENGLISH.test(text) && !FOREIGN.test(text);

export interface Misfit {
  readonly at: number;
  readonly found: string;
  /** The small word or the ending as it goes there. */
  readonly right: string;
}

/** Words that begin with a vowel and may stand behind a letter, "point a is", or that are said with another sound. */
const NOT_AN = /^(?:and|or|in|is|at|on|of|as|if|are|also|into|only|under|after|against|above|among|off|over|out|up|it|its|each|either|any|all|an|one|once|ones|oneself|ouija|eu\p{L}*|ew\p{L}*|ois\p{L}*)$/iu;
/** "Unusual" and "upper", but not "union" or "user". */
const AN_U = /^(?:un[^ia]|up|umb|ugl|ult|ush)/iu;
const SILENT_H = /^(?:hour|honest|honou?r|heir)/iu;
/** "An 8", "an 11", "an 18", "an 80" and all that are read so. */
const AN_NUMBER = /^(?:8\d*|8\d{0,2}(?:,\d{3})+|11|18|1[18](?:,\d{3})+)$/u;
const ARTICLE = /(?<![\p{L}\p{N}.’'(&/-])(?<a>an?|An?) (?:(?<sign>[£$€]?)(?<n>\d{1,3}(?:,\d{3})+|\d+)(?=(?:\.\d+)?(?:%|-\p{L}| ?\p{L}))|(?<w>\p{L}\p{Ll}{2,}))(?![\p{Lu}])/gu;

/** A name that begins as no word does, "nginx", "mkdir", and is read by its letters or in a way of its own. */
const SPELT = /^(?!(?:[bcdfgkpst]?[hlrw]|[cpt]h[lrw]|sph|schw|gn|kn|mn|p[nst]|s[cfhkmnpqtv]|sch|sc[lr]|s[hkp][lr]|spl|str|squ|t[sz]|cz|dj|dv|kv|gj|bj|fj|hj|j|kj|qu|sj|skj|stj|tj|w[hr]|rh|ll)[aeiouy])[bcdfghjklmnpqrstvwxz]{2}/iu;

/** Whether "an" goes before the number or the word; null where it may be read either way. */
function takesAn(n: string | undefined, w: string | undefined): boolean | null {
  // "An 1100 seat hall" may be eleven hundred.
  if (n !== undefined) return /^1[18]\d\d$/u.test(n) ? null : AN_NUMBER.test(n);
  if (w === undefined || !/[aeiouy]/iu.test(w) || SPELT.test(w)) return null;
  if (/^h/iu.test(w)) return SILENT_H.test(w) ? true : null;
  if (/^u/iu.test(w)) return AN_U.test(w) ? true : null;
  if (/^[aeio]/iu.test(w)) return NOT_AN.test(w) ? null : true;
  return /^[bcdfgjklmnpqrstvwz]/iu.test(w) ? false : null;
}
const articlesIn = (text: string): Misfit[] =>
  [...text.matchAll(ARTICLE)].flatMap((m): Misfit[] => {
    const a = m.groups?.["a"] ?? "";
    // "Block A opens": a capital letter is the article at a sentence's start alone.
    if (/^A/u.test(a) && !/(?:^|[.!?:•] )["“‘']?$/u.test(text.slice(0, m.index))) return [];
    const is = takesAn(m.groups?.["n"], m.groups?.["w"]);
    // "Vitamin a tablets", "option a 8 m boat": a letter.
    if (is === null || is === (a.length === 2) || /(?<!\p{L})(?:vitamin|option|point|part|item|clause|group|plan|type|class|section|schedule|annex|appendix|hepatitis|grade|figure|table) $/iu.test(text.slice(0, m.index))) return [];
    return [{ at: m.index, found: m[0], right: `needs "${is ? "an" : "a"}"` }];
  });

const ORDINAL = /(?<![\p{L}\d.,/])(?<n>\d{1,4})(?<end>st|nd|rd|th)(?![\p{L}\d])/gu;
const endOf = (n: number): string => (n % 100 >= 11 && n % 100 <= 13 ? "th" : (["th", "st", "nd", "rd"][n % 10] ?? "th"));
const ordinalsIn = (text: string): Misfit[] =>
  [...text.matchAll(ORDINAL)].flatMap((m): Misfit[] => {
    const [n, end] = [Number(m.groups?.["n"]), m.groups?.["end"] ?? ""];
    // "9st 4lb" is a weight.
    return endOf(n) === end || (end === "st" && /^ ?\d|stone|\blbs?\b/iu.test(text.slice(m.index + m[0].length))) ? [] : [{ at: m.index, found: m[0], right: `${n}${endOf(n)}` }];
  });

/** What a text's small words and endings do not fit, by its own words alone. */
export const misfitsIn = (text: string): Misfit[] => (isEnglish(text) ? [...articlesIn(text), ...ordinalsIn(text)] : []);

const TIMES = "day|week|month|year|hour|minute|night|weekend";
/** Words that are the same for one and for several. */
const SAME = /(?:ss|us|is|ies)$|^(?:series|means|premises|headquarters|works|barracks|crossroads|gallows|goods|savings|lens|gas|news|sales|sports|arms|accounts|operations|systems)$/iu;
/** Words that a number is the name of: "Phase 1 beds". */
const NAMED = /(?<!\p{L})(?:table|phase|level|stage|group|category|class|type|zone|tier|year|week|day|section|part|no\.?|number|version|page|step|round|unit|grade|band|lot|block|room|pier|berth|tranche|quarter|period|schedule|annex|appendix|figure|chapter|clause|item|priority|division|league|team|crew|shed|gate|bed|row|scenario|option|plan|and|or|to|by|of) $/iu;
const MANY = /(?<![\p{L}\d.,/£$€#–-])1 (?<noun>\p{Ll}{2,}s)(?![\p{L}’'-])/gu;
const ONE = /(?<![\p{L}\d.,/£$€#–-])(?<n>[2-9]|[1-9]\d+) (?<noun>\p{Ll}{3,})(?=$|[.,;:)]| (?:is|are|was|were|in|of|and|or|at|on|to|with|a|per|each|before|after)(?!\p{L}))/gu;

const SMALL = /^(?:the|an?|of|with|for|and|or|in|at|on|only|just|we|you|they|has|have|had|from|by|to|these|those|our|your|their|its|this|all|about|up|is|are|than|plus|another)$/iu;
/** Whether a number is the name of what stands before it, "Run 1 uses the shed": by a capital, or as the texts number several so. */
function isLabelled(before: string, texts: readonly string[]): boolean {
  const word = /(\p{L}+) $/u.exec(before)?.[1];
  if (word === undefined || SMALL.test(word)) return false;
  if (/^\p{Lu}/u.test(word)) return true;
  const numbers = new Set(texts.flatMap((t) => [...t.matchAll(new RegExp(`(?<!\\p{L})${word} (\\d+)(?![\\d.,]*\\d)`, "giu"))].map((m) => m[1])));
  return numbers.size > 1;
}

/** What stands before a number that may be the price or the name of the thing after it: "the 35 fee", "a 7 iron", "our 40 bus". */
const PICKS = /(?<!\p{L})(?:the|an?|this|that|each|every|another|my|your|his|her|its|our|their|\p{L}+['’]s) $/iu;
/** What follows a stretch of time that is counted all the same: "the 14 day after". */
const COUNTED = /^ (?:of|after|before|from)(?!\p{L})/u;

/** A number that became one, or several, before a noun that stayed: "1 boats", "3 boat"; by the old texts, where it fitted. */
export function countsSince(text: string, was: readonly string[], all: readonly string[]): Misfit[] {
  const isTime = (noun: string): boolean => new RegExp(`^(?:${TIMES})s?$`, "u").test(noun);
  const isName = (noun: string, at: number): boolean => NAMED.test(text.slice(0, at)) || (!isTime(noun) && isLabelled(text.slice(0, at), [...was, ...all]));
  const many = [...text.matchAll(MANY)].flatMap((m): Misfit[] => {
    const noun = m.groups?.["noun"] ?? "";
    if (SAME.test(noun) || isName(noun, m.index) || !(isTime(noun) || isEnglish(text))) return [];
    const before = new RegExp(`(?<![\\p{L}\\d.,/])(?!1 )\\d+ ${noun}(?!\\p{L})`, "u");
    return was.some((t) => before.test(t)) ? [{ at: m.index, found: m[0], right: "one alone" }] : [];
  });
  const one = [...text.matchAll(ONE)].flatMap((m): Misfit[] => {
    const noun = m.groups?.["noun"] ?? "";
    if (/s$/u.test(noun) || isName(noun, m.index) || !(isTime(noun) || isEnglish(text))) return [];
    if (PICKS.test(text.slice(0, m.index)) && !(isTime(noun) && COUNTED.test(text.slice(m.index + m[0].length)))) return [];
    const [before, several] = [new RegExp(`(?<![\\p{L}\\d.,/])(?:1|one|an?) ${noun}(?!\\p{L})`, "iu"), new RegExp(`(?<!\\p{L})${noun}s(?!\\p{L})`, "iu")];
    return was.some((t) => before.test(t)) && (isTime(noun) || all.some((t) => several.test(t))) ? [{ at: m.index, found: m[0], right: "several" }] : [];
  });
  return [...many, ...one];
}
