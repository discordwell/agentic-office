// The words that lead from one slide into the next, "Next we move on to the cranes", and which title they name.

/** Ways to say that something comes next, in English, German, French and Spanish: none that merely holds the word. */
const LEADS = new RegExp(
  [
    /^(?:(?:and|so|then|now),? )?next(?: up)? ?[:–—]/u,
    /^(?:(?:and|so|then|now),? )?next(?: up)?, (?:\S+ ){0,3}\S+$/u,
    /^(?:(?:and|so|then|now),? )?next(?: up)?,? (?:the|our|what|how|why|who|where|when|one|two|three)\b/u,
    /\bnext,? (?:we|i|let|is|are|comes?|up)\b/u,
    /\b(?:we|i|us|let['’]s|now)\b(?:['’]ll)?(?: \w+){0,3} (?:mov\w+|go|going|com\w+|pass)(?: now)? (?:on|over) to\b/u,
    /\b(?:we|i|us|let['’]s)\b(?:['’]ll)?(?: \w+){0,3} turn(?:ing)?(?: now| next)? to\b/u,
    /\b(?:this|that|which) (?:leads|brings|takes) (?:us|me) (?:on |straight )?to\b/u,
    /\b(?:up next|coming up|comes next)\b/u,
    /\bthe (?:next|following) slide\b/u,
    /^als nächstes\b|\bnächsten? folie\b|\bkommen wir (?:nun |jetzt |dann )?zu[mr]?\b|\bweiter (?:geht es |geht['’]s )?mit\b/u,
    /^ensuite ?[:,]|\bpassons (?:maintenant |ensuite )?(?:à|aux?)\s|\bdiapositive suivante\b/u,
    /^a continuación\b|\bpas[ae]mos (?:ahora )?a\b|\bsiguiente diapositiva\b/u,
  ]
    .map((r) => r.source)
    .join("|"),
  "iu",
);
/** Words that no title is known by. */
const COMMON: ReadonlySet<string> = new Set(
  "the and for our are was its you how why what who let now next then this that with from into will has have slide der die das und wie was les des une est los las del una que".split(" "),
);
/** So many letters at the start of two words make them one, "dredge" and "dredging", where so few follow. */
const SAME = 4;
const ENDING = 3;

const wordsOf = (text: string): string[] => (text.toLowerCase().match(/[\p{L}\p{N}]{3,}/gu) ?? []).filter((w) => !COMMON.has(w));

function isLike(a: string, b: string): boolean {
  if (a === b) return true;
  let same = 0;
  while (same < a.length && a[same] === b[same]) same++;
  return same >= SAME && same >= Math.max(a.length, b.length) - ENDING;
}

/** The sentences of a text's lines that lead into what comes next. */
export const leadsIn = (lines: readonly string[]): string[] => lines.flatMap((l) => l.split(/(?<=[.!?…])\s+/u)).filter((s) => LEADS.test(s.replace(/[.!?…]+$/u, "")));

/** How much of a title a sentence that leads on names, 0 to 1, past the words that lead. */
export function namesOf(sentence: string, title: string): number {
  const lead = LEADS.exec(sentence.replace(/[.!?…]+$/u, ""));
  const past = lead === null || lead[0].length === sentence.replace(/[.!?…]+$/u, "").length ? sentence : sentence.slice(lead.index + lead[0].length);
  const [said, words] = [wordsOf(/[\p{L}\p{N}]{3}/u.test(past) ? past : sentence), wordsOf(title)];
  return words.length === 0 ? 0 : words.filter((w) => said.some((s) => isLike(s, w))).length / words.length;
}
