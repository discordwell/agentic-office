// Works in brackets behind a word that asks for their names: "as in (Hale, 2019; Orr & Penn, 2017)", as numbered
// citations leave them that served as names ("as in [18,19]") and were written anew by author and year.
import { listed, wordRead, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const MONTH = "(?:Jan|Feb|Mar|Apr|May|June?|July?|Aug|Sept?|Oct|Nov|Dec)(?:uary|ruary|ch|il|ust|ember|ober)?\\b";
const NAME = `(?!${MONTH})\\p{Lu}[\\p{L}’'-]*`;
const NAMES = `${NAME}(?:,? (?:and|&|et al\\.?|${NAME}))*`;
const YEARS = "(?:19|20)\\d\\d[a-z]?(?:, (?:19|20)\\d\\d[a-z]?)*(?:, pp?\\. ?[\\d–-]+)?";
const WORK = `${NAMES},? ${YEARS}`;
const WORKS = `\\((${WORK}(?:; ${WORK})*)\\)`;
const CITED = new RegExp(WORKS, "gu");
/** Of what "in" is said that needs a work's name behind it: not of "took part in (Hale, 2019)". */
const OF_WORKS = "[Aa]s|[Rr]eported|[Dd]escribed|[Ss]hown|[Gg]iven|[Ff]ound|[Ss]een|[Pp]resented|[Dd]iscussed|[Oo]utlined|[Pp]ublished|[Uu]sed|[Rr]anges?|[Vv]alues?|[Dd]ata|[Tt]hose|[Mm]ethods?";
const BEHIND = new RegExp(`\\b(?:(?:${OF_WORKS}) in|[Aa]ccording to|[Bb]y) ${WORKS}`, "gu");
/** Works in brackets from which on a paper cites by author and year. */
const CITES = 3;
const NAMED = 3;

/** A work as the words of a sentence: "Orr & Penn, 2017" as "Orr and Penn (2017)". */
const asWords = (work: string): string => {
  const [, names = work, years = ""] = new RegExp(`^(${NAMES}),? (${YEARS})$`, "u").exec(work) ?? [];
  return `${names.replace(/ & /gu, " and ")} (${years})`;
};

export function citedNames({ was, now }: WordLook): Finding[] {
  const [stood, stands] = [was, now].map((doc) => (doc === null ? "" : wordRead(doc).paras.map((p) => p.said).join("\n"))) as [string, string];
  const found = [...stands.matchAll(BEHIND)].filter(([all]) => !stood.includes(all));
  if (found.length === 0 || [...stands.matchAll(CITED)].length < CITES) return [];
  const said = found.slice(0, NAMED).map(([all]) => `"${all}"`);
  const better = found.slice(0, NAMED).map(([all, works = ""]) => `"${all.slice(0, all.indexOf("("))}${listed(works.split("; ").map(asWords))}"`);
  return [
    {
      key: `cited names ${said.join("|")}`,
      at: "the text",
      seen: `${listed(said)}${found.length > NAMED ? ` and ${found.length - NAMED} more` : ""}: the sentence needs the names there, and they stand in brackets`,
      fix: `Write ${listed(better)}`,
      rank: 3,
    },
  ];
}
