// A range that runs backwards since one of its ends was changed alone: "14 to 12 rowers" where "8 to 12" stood, "£50–£40",
// "between 60 and 40". Clock times may run so, "9 to 5", and a fall is told so, "from 60 to 40": both are passed over.
import type { Untwice } from "./said-twice.ts";

const N = "[£$€]?\\d{1,3}(?:,\\d{3})+(?:\\.\\d+)?|[£$€]?\\d+(?:\\.\\d+)?";
const UNIT = "%|mm|cm|km|kg|ml|m|g|l|ha|kWh|°C|°F";
const RANGE = new RegExp(`(?<![\\p{L}\\d.,:/–—#-])(?<between>between )?(?<a>${N})(?: ?(?:${UNIT}))?(?<to> ?[–—-] ?| to | and )(?<b>${N})(?![\\p{Lu}\\d]|[.,:/–—-]\\d)(?<unit> ?(?:${UNIT})(?!\\p{L}))?(?: (?<noun>\\p{L}+))?`, "giu");
/** What tells of a move from the one to the other, of a score, or of a clock. */
const MOVED =
  /(?<!\p{L})(?:from|won|win|wins|lost|beat|beats|drew|draw|score[ds]?|against|ris\p{L}*|rose|fell|fall\p{L}*|drop\p{L}*|down|cut|reduc\p{L}*|lower\p{L}*|chang\p{L}*|instead|o'clock|noon|midnight|daily|open\p{L}*|clos\p{L}*|am|pm|a\.m\.|p\.m\.|voted?|votes|odds|ratio)(?!\p{L})/iu;
const CLOCK = /^(?:shifts?|hours|hrs?|weekdays|mondays|sundays|jobs?)$/iu;

interface Range {
  readonly text: string;
  readonly at: number;
  readonly from: number;
  readonly to: number;
}
const numberIn = (t: string): number => Number(t.replace(/[^\d.]/gu, ""));
const rangesIn = (text: string): Range[] =>
  [...text.matchAll(RANGE)].flatMap((m): Range[] => {
    const { between, a = "", to = "", b = "", unit, noun = "" } = m.groups ?? {};
    // "The 8 and 12 berth rows" are two numbers.
    if (/and/u.test(to) !== (between !== undefined) || /^[£$€]/u.test(a) !== /^[£$€]/u.test(b)) return [];
    const [from, end] = [numberIn(a), numberIn(b)];
    const isCounted = unit !== undefined || /^[£$€]/u.test(a) || (/(?:\p{Ll}s|people)$/u.test(noun) && !CLOCK.test(noun));
    // "10 to 2" may be hours, "2-1" a score or a section.
    if (!isCounted && (between === undefined || Math.max(from, end) <= 24)) return [];
    return [{ text: `${a}${to}${b}`, at: m.index + (between?.length ?? 0), from, to: end }];
  });

/** The ranges of a sentence that ran upwards before a save and do not after it. */
export function backwardsIn(was: string, now: string): Untwice[] {
  const [olds, news] = [rangesIn(was), rangesIn(now)];
  if (olds.length !== news.length || MOVED.test(now)) return [];
  return news.flatMap((r, k): Untwice[] => {
    const old = olds[k];
    return old === undefined || old.from >= old.to || r.from <= r.to ? [] : [{ at: r.at, shows: r.text, was: `"${old.text}"`, now: "ends below where it begins", figures: r.text.match(new RegExp(N, "gu")) ?? [] }];
  });
}
