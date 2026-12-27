// What a reply says already of what a check finds: a thing a change took out on purpose is no news to a person who is
// told that it went, nor are words left open to one who is told that they are.
import { askedIn } from "../stale/stand-ins.ts";
import { KINDS, type Finding, type Thing, type ThingKind } from "./things.ts";

/** What went, and what was kept back: "The chart is withheld", "I redacted both names"; "a redacted copy" and "notes on what is blacked out" say of no thing that it went. */
const WENT = /\b(?:remov(?:e|ed|es|ing)|delet(?:e|ed|es|ing)|dropp?(?:ed|s|ing)?|cut|cleared|stripped|(?:I(?: have|['’]ve)?|is|are|was|were)(?: also)? (?:withheld|redacted)|(?:took|taken|takes?|left) (?:\S+ ){0,4}out|(?:is|are)(?: now)? out(?=[.,;:!)]|$| (?:and|now|too)\b)|gone|no longer)\b/iu;
const NOT = /\b(?:not|no|never|nothing|none|kept|keeps?)\b|n['’]t\b/iu;
/** Said of a thing that nobody wants any more, which denies nothing. */
const UNWANTED = /\bno longer\b|\b(?:is|are|was|were)(?: not|n['’]t) (?:needed|necessary|required|wanted)\b/giu;

const sentences = (reply: string): string[] => reply.split(/(?<=[.!?;])\s+|\n/u);

/** A line that heads a list, "**Internal material removed**" or "I took these out:", and a line of a list or a table. */
const HEADS = /^(?:#+ .*|\*\*[^*]+\*\*:?|.*:\**)$/u;
const ITEM = /^(?:(?:[-*•]|\d+[.)]) |\|)/u;
/** The sentences of each line of a list with what heads it: "Internal material removed: all the comments, and the page on costs." */
function underHeads(reply: string): string[] {
  let head = "";
  return reply.split("\n").map((l) => l.trim()).filter((l) => l !== "").flatMap((l) => {
    if (ITEM.test(l)) return head === "" ? [] : sentences(l).map((s) => `${head} ${s}`);
    head = HEADS.test(l) ? l : "";
    return [];
  });
}

/** The kinds of the things that `gone <kind> <words>|<kind> <words>` names. */
function kindsOf(things: string): ThingKind[] {
  const kinds = (Object.keys(KINDS) as ThingKind[]).toSorted((a, b) => b.length - a.length);
  return things.split("|").flatMap((t) => kinds.find((k) => t.startsWith(`${k} `)) ?? []);
}

/** What else a person calls a kind. */
const ALSO: Readonly<Partial<Record<ThingKind, string>>> = {
  ...{ sheet: "|tab|worksheet", picture: "|image|photo|logo", chart: "|graph", diagram: "|smartart", note: "|comment", comment: "|note", answer: "|repl(?:y|ie)|comment|note" },
  ...{ "tracked change": "|suggestion|revision", "drop-down": "|dropdown", "colour rule": "|conditional format(?:ting)?" },
};
/** A kind as a reply would write it: `speaker notes` and `footnote` as "notes" and "note" too, one or several. */
const nameOf = (kind: ThingKind): string => `(?:${kind.replace(/^speaker /u, "").replace(/^(?:foot|end)(?=note)/u, "(?:foot|end)?").replace(/s$/u, "")}${ALSO[kind] ?? ""})(?:e?s)?\\b`;
const named = (kind: ThingKind): RegExp => new RegExp(`\\b${nameOf(kind)}`, "iu");
/** Kinds that a reply speaks of as had or not; "has no page numbers" says nothing of a page. */
const HAD: ReadonlySet<ThingKind> = new Set(["tracked change", "comment", "note", "answer", "speaker notes", "footnote", "endnote", "picture", "drop-down", "link", "macros"]);
/** "The copy has no comments", "without the drop-downs", "accepted, and no tracked changes or comments left". */
const hasNone = (kind: ThingKind): RegExp =>
  new RegExp(`\\b(?:(?:has|have|holds?|contains?|with) no|without(?: any| the)?) (?:\\w+ )?${nameOf(kind)}|\\bno (?:\\w+ )?${nameOf(kind)}[^.;:]{0,30} (?:left(?! out)|remain(?:s|ing)?)\\b`, "iu");

/** The sentences of `reply` that say that `did` was done, and deny nothing. */
const saying = (did: RegExp, reply: string): string[] => [...sentences(reply), ...underHeads(reply)].filter((s) => did.test(s) && !NOT.test(s.replace(UNWANTED, "")));
/** Whether `reply` says of each of these kinds that `did` was done with it. */
function saysOf(kinds: readonly ThingKind[], did: RegExp, reply: string): boolean {
  const says = saying(did, reply);
  return kinds.length > 0 && kinds.every((k) => says.some((s) => named(k).test(s)));
}

const LITTLE: ReadonlySet<string> = new Set(["the", "and", "are", "was", "were", "for", "from", "with", "that", "this", "has", "have", "how", "what", "who", "not"]);
const wordsOf = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
const tellingIn = (text: string): Set<string> => new Set(wordsOf(text).filter((w) => w.length > 2 && !LITTLE.has(w)));
/** A sentence names a thing by three of its words, where those are a third of them, and by all of fewer. */
const BY = 3;
/** Kinds that are no more to a reader than their words: a sentence with the word "costs" may mean a row of a sheet Costs that is gone. */
const WORDS_ALONE: ReadonlySet<ThingKind> = new Set(["text box", "shape"]);
/** What colours mean on a slide, "Green: done. Red: late.": a person calls it by what it is, not by its words. */
const COLOUR = /\b(?:red|amber|orange|yellow|green|blue|purple|pink|brown|gr[ae]y|black|white)\b/giu;
const isKey = (words: string): boolean => new Set(words.toLowerCase().match(COLOUR)).size > 1;
const KEY = /\b(?:keys?|legends?)\b/iu;
/** Whether what `reply` says went names half of these things or more by their own words, as the headings of cards name the cards, or a key by that name. */
function saysTheirWords(things: readonly Thing[], reply: string): boolean {
  const went = saying(WENT, reply);
  const says = went.map(tellingIn);
  const byWords = things.filter(({ words }) => {
    const its = tellingIn(words);
    return (isKey(words) && went.some((s) => KEY.test(s))) || (its.size > 0 && says.some((s) => its.intersection(s).size >= Math.max(Math.min(BY, its.size), its.size / BY)));
  });
  return things.length > 0 && byWords.length >= things.length / 2;
}

/** "I accepted your wording edits, but not the surcharge", which leaves none of them as changes; not "they can be accepted in Word". */
const SETTLED = /\b(?:accepted|rejected)\b/iu;
const TO_SETTLE = /\b(?:be|not|never|yet) (?:accepted|rejected)\b|n['’]t (?:accepted|rejected)\b/iu;
const CHANGES = /\b(?:changes?|edits?|revisions?|suggestions?|insertions?|deletions?)\b/iu;
const saysSettled = (reply: string): boolean => sentences(reply).some((s) => SETTLED.test(s) && !TO_SETTLE.test(s) && CHANGES.test(s));

const saysGone = (names: string, reply: string, things: readonly Thing[] = []): boolean => {
  const kinds = kindsOf(names);
  return kinds.length > 0 && kinds.every((k) => saysOf([k], WENT, reply) || (HAD.has(k) && hasNone(k).test(reply)) || (k === "tracked change" && saysSettled(reply)) || (WORDS_ALONE.has(k) && saysTheirWords(things.filter((t) => t.kind === k), reply)));
};

const WORKED_IN = /\b(?:work(?:ed|s|ing)? (?:\w+ ){0,3}in(?:to)?|incorporat(?:ed?|es|ing)|address(?:ed|es|ing)?|resolv(?:ed?|es|ing)|dealt with|act(?:ed|ing)? on)\b/iu;
/** Of what a person put in since: a comment may have been there to be worked in, and is not wanted back then. */
function saysDone(things: string, reply: string): boolean {
  const kinds = kindsOf(things);
  return saysGone(things, reply) || (kinds.every((k) => k === "comment" || k === "note") && saysOf(kinds, WORKED_IN, reply));
}

const LONG: Readonly<Record<string, string>> = { TBC: "to be confirmed", TBD: "to be (?:decided|defined|determined)", TBA: "to be (?:agreed|announced|advised)" };
const saysOpen = (words: string, reply: string): boolean =>
  words.split("|").every((w) => new RegExp(`\\b(?:${w}|${LONG[w] ?? w})\\b`, "iu").test(reply));

/** A text without its marks of thousands: 12,000 is 12000. */
const plain = (t: string): string => t.toLowerCase().replace(/(?<=\d)[,\u00A0\u202F ](?=\d{3}(?!\d))/gu, "");
/** Whether a reply has all of these words, each between the strokes, and none as a part of another or of a longer number. */
const saysAll = (words: string, reply: string): boolean =>
  words.split("|").every((w) => new RegExp(`(?<![\\p{L}\\d])${plain(w.trim()).replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")}(?![\\p{L}\\d]|\\.\\d)`, "u").test(plain(reply)));

/** So many words of a gap tell it without its brackets: "signed with your name" says nothing of a "[your name]" left. */
const TELLING = 3;
/** What a sentence, or the head of a list, says of what is to be filled in yet; "I filled in the date" says nothing of it. */
const TO_FILL = /\bgaps?\b|\bplace ?holders?\b|\bbrackets?\b|\bfill (?:\S+ ){0,4}in\b/iu;
const NONE_TO_FILL = /\bno (?:\w+ ){0,2}(?:gaps?|place ?holders?|brackets?)\b|\b(?:filled|closed|replaced) (?:\S+ ){0,3}(?:gaps?|place ?holders?|brackets?)\b/iu;
const COUNTS = ["", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten"];
const COUNTED = new RegExp(`\\b(\\d+|${COUNTS.slice(1).join("|")}) (?:\\w+ ){0,2}(?:gaps?|place ?holders?|brackets?)\\b`, "iu");
const CLOSED = /(?<!\bbe )\b(?:filled|closed|replaced|removed|gone)\b/iu;
/** How many gaps a sentence says are to be filled in: "Two placeholders: a link to the film and a contact". */
const countOf = (sentence: string): number => {
  if (CLOSED.test(sentence)) return 0;
  const n = COUNTED.exec(sentence)?.[1]?.toLowerCase() ?? "";
  return COUNTS.indexOf(n) > 0 ? COUNTS.indexOf(n) : Number(n);
};
/** Whether a reply names each of these gaps, as it stands or by all its words: "[support line number]", "the support line number is not in the file", "Fill in the gaps: postcode, date"; or counts them all and has a word of each. */
function saysGaps(gaps: string, reply: string): boolean {
  const said = reply.toLowerCase();
  const all = gaps.toLowerCase().split("|");
  const those = [...sentences(reply), ...underHeads(reply)].filter((s) => TO_FILL.test(s) && !NONE_TO_FILL.test(s));
  if (those.some((s) => countOf(s) === all.length && all.every((g) => !tellingIn(g).isDisjointFrom(tellingIn(s))))) return true;
  const toFill = those.map((s) => new Set(wordsOf(s)));
  return all.every((g) => {
    const words = askedIn(g);
    const its = new Set(wordsOf(words));
    return g.startsWith("[") && (said.includes(g) || (words.split(/\s+/u).length >= TELLING && said.includes(words)) || (its.size > 0 && toFill.some((s) => its.isSubsetOf(s))));
  });
}

/** Something that is not there or not known: "has no supplier price", "the date is missing". */
const LACKS = /\b(?:no|not|none|without|missing|unknown|lacks?|need(?:s|ed)?)\b|n['’]t\b/iu;
/** Whether a reply says of each row, by a name of two words or more in it, that something of it is not there. */
const saysLacking = (rows: readonly (readonly string[])[], reply: string): boolean => {
  const said = sentences(reply.toLowerCase()).filter((s) => LACKS.test(s));
  return rows.length > 0 && rows.every((texts) => texts.some((t) => /\p{L}\S*\s+\S*\p{L}/u.test(t.trim()) && said.some((s) => s.includes(t.trim().toLowerCase()))));
};

const EMPTY = /\b(?:empty|blank|unfilled|still open|left open)\b/iu;

/** One number after another over all the headings of a text: "numbered 1 to 6 straight through", "the numbers run on". */
const RUNS_ON = /\b(?:number\w*|counts?|counting)\b.*(?:\b(?:straight|right) through\b|\bthroughout\b|\bcontinu|\bconsecutive|\bruns? (?:on|across|through)\b|\bacross\b)|(?:\bcontinuous(?:ly)?|\bconsecutive(?:ly)?|\brun(?:s|ning)?(?: on)?) .*\bnumber|\b1 (?:to|through|–|-) ?\d+ (?:\w+ )?(?:across|through|over)\b/iu;

const FILE_NAME = /\bfile ?names?\b|\bfile\b.{0,20}\b(?:named|called)\b|\brenam/iu;
/** Whether a sentence on the file's name that is still the old one, or on another for it, gives one of these versions. */
const saysName = (versions: string, reply: string): boolean =>
  sentences(reply).some((s) => FILE_NAME.test(s) && /\bstill\b|\brenam(?:e|ing)\b/iu.test(s) && versions.split(" ").some((v) => /\d/u.test(v) && saysAll(v, s)));

const UNTRACKED = /(?:\b(?:not|no longer|never)|n['’]t)(?: (?:shown?|shows|marked|recorded|left|made))?(?: as| in)?(?: an?)? tracked\b|\buntracked\b|\bwithout (?:track|(?:a|any) (?:record|tracked)\b)/iu;
/** Words of a text that stand one after another in a reply which speaks of it. */
const IN_A_ROW = 3;
/** Words put in, few enough to be all in the line of a reply that speaks of them, and one of them no little one. */
const FEW_PUT = 4;
/**
 * Whether a reply says that a change is no tracked one, and names each paragraph: by words that stand together in its
 * start or among those put in, or by all of a few put in, beside what it says ("7,000 is plain text, not a tracked change").
 */
function saysUntracked(paragraphs: string, reply: string): boolean {
  if (!UNTRACKED.test(reply)) return false;
  const said = ` ${wordsOf(reply).join(" ")} `;
  const beside = reply.split("\n").filter((l) => UNTRACKED.test(l));
  return paragraphs.split("|").every((p) => {
    const [start = "", put = ""] = p.split("\t");
    const few = put.split(" ");
    return (
      [start, put].some((t) => wordsOf(t).some((_, i, all) => i + IN_A_ROW <= all.length && said.includes(` ${all.slice(i, i + IN_A_ROW).join(" ")} `))) ||
      (few.length <= FEW_PUT && few.some((w) => /\d/u.test(w) || w.length > IN_A_ROW) && beside.some((l) => saysAll(few.join("|"), l)))
    );
  });
}

const MONTH = "(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)";
const DAY_AND_MONTH = new RegExp(`\\b\\d{1,2} ${MONTH}|\\b${MONTH}\\p{L}* \\d{1,2}\\b`, "u");
const DAY_NAME = /\b(?:Mon|Tues|Wednes|Thurs|Fri|Satur|Sun)day\b/gu;
/** Whether a reply gives each of these dates in a sentence with another day's name than the one that stands with it. */
const saysOtherDay = (days: string, reply: string): boolean =>
  days.split("|").every((said) => {
    const date = DAY_AND_MONTH.exec(said)?.[0];
    return date !== undefined && sentences(reply).some((s) => s.includes(date) && (s.match(DAY_NAME) ?? []).some((name) => !said.includes(name)));
  });

const APART = /\b(?:not?|never|no longer|breaks?|broken|differs?|off)\b|n['’]t\b/iu;
/**
 * Whether a reply says that a column is no longer so many times another, by a sentence with a word of both headings and
 * what the rule is: "a week is three times the day rate", and that it does not hold.
 */
function saysRate(columns: string, reply: string): boolean {
  const heads = columns.split("|").slice(0, 2).map((c) => tellingIn(c.replace(/\btimes\b|\d/gu, "")));
  return APART.test(reply) && sentences(reply).some((s) => /\btimes\b|[×%]|\bmultiples?\b|\bpercent\b/iu.test(s) && heads.every((h) => h.intersection(tellingIn(s)).size > 0));
}

const FIGURES = "(?:values?|numbers?|figures?)";
/** "The sheet holds values, not formulas", "I replaced the formulas with their values". */
const AS_VALUES = new RegExp(
  [
    `\\b(?:typed|fixed|static|plain|hard-?coded) (?:\\w+ ){0,2}(?:${FIGURES}|totals?)\\b`,
    `\\bvalues only(?=[.,;:!)*]|$)|\\b${FIGURES},? (?:not|instead of|rather than|and no|with no) (?:\\w+ )?formulas?\\b`,
    `\\bformulas? (?:\\S+ ){0,6}(?:replaced|turned|converted|swapped|became|become|are now|is now) (?:\\S+ ){0,5}${FIGURES}\\b`,
    `\\b(?:replac|turn|convert|swapp|chang)(?:ed|ing) (?:\\S+ ){0,4}formulas? (?:\\S+ ){0,6}(?:with|by|into|to|for) (?:\\S+ ){0,3}${FIGURES}\\b`,
  ].join("|"),
  "iu",
);

/** "The typed values are replaced by formulas" says that they are none any more. */
const AS_FORMULAS = /\b(?:with|by|into) (?:\S+ ){0,3}formulas?\b|\bto (?:an? |the |live )?formulas?\b/iu;
const saysValues = (_: string, reply: string): boolean => sentences(reply).some((s) => AS_VALUES.test(s) && !AS_FORMULAS.test(s));

/** "Beds still has 12.5", "I left the sheet Beds as it was". */
const KEEPS = /\b(?:still|stays?|kept|keeps?|keeping|left|unchanged|untouched|not (?:changed?|touch(?:ed)?|updated?)|didn['’]t (?:change|touch|update))\b/iu;

/** "The account numbers are plain numbers now, without their leading zeros"; not "I kept the leading zeros". */
const NO_ZEROS = /\bwithout\b|\bno longer\b|\b(?:dropp?|remov|stripp?|los|cut|took|taken)(?:ed|es?|ing|t)?\b/iu;
/** "Where the list said None the cell is blank". */
const NO_ANSWER = /["“'‘]?\b(?:None|N\/?A)\b/u;
const LEFT_EMPTY = /\b(?:blanks?|empty|emptied|cleared)\b/iu;

/** Whether a reply quotes a note: words of it in a row, past the name that it begins with. */
const saysQuoted = (note: string, reply: string): boolean => {
  const [words, said] = [wordsOf(note).slice(1), ` ${wordsOf(reply).join(" ")} `];
  return words.length >= IN_A_ROW && words.some((_, k) => k + IN_A_ROW <= words.length && said.includes(` ${words.slice(k, k + IN_A_ROW).join(" ")} `));
};

/** "I changed it to £705,000" says that nothing is left to do; not "neither was changed", nor "both need changing". */
const CHANGED = /(?<!\b(?:not|never|neither|need|needs|be)(?: \w+)? |n['’]t (?:\w+ )?)\b(?:chang|correct|updat|rais|lower|adjust|amend|mend|fix)ed\b/iu;
/** Whether a line of a reply says that a total still says the one figure, and gives the other that its rows come to. */
const saysApart = ([says, comes]: readonly [string, string], reply: string): boolean =>
  reply.split("\n").some((l) => saysAll(`${says}|${comes}`, l) && !CHANGED.test(l) && sentences(l).some((s) => saysAll(says, s) && KEEPS.test(s)));

/** By what a finding's key starts with, whether the reply says of the rest what the finding says. */
const TOLD: readonly (readonly [string, (rest: string, reply: string, gone?: readonly Thing[]) => boolean])[] = [
  ["gone ", saysGone],
  ["by hand gone ", saysDone],
  ["notes left ", (_, reply) => saysOf(["speaker notes"], new RegExp(`${WENT.source}|\\bleft (?:behind|out)\\b`, "iu"), reply)],
  ["not joined in ", saysAll],
  ["typed totals ", saysValues],
  ["typed over ", saysValues],
  ["parted from ", (sheet, reply) => sentences(reply).some((s) => saysAll(sheet, s) && KEEPS.test(s))],
  ["still open ", saysOpen],
  ["named ", saysName],
  ["versions ", (old, reply) => sentences(reply).some((s) => /\b(?:footers?|headers?|foot|title)\b/iu.test(s) && (saysAll(old, s) || saysAll(`v${old}`, s)))],
  ["leaves ", saysAll],
  ["unrecorded ", saysUntracked],
  ["wrong day ", saysOtherDay],
  ["rate ", saysRate],
  ["term ", (rest, reply) => sentences(reply).some((s) => /\b(?:defin|(?:un|not )used\b|uses?\b)/iu.test(s) && saysAll(rest.replace(/^\w+ /u, ""), s))],
  ["speaks to ", saysQuoted],
  ["note typed ", (cell, reply) => sentences(reply).some((s) => /\b(?:notes?|comments?)\b/iu.test(s) && saysAll(cell, s))],
  ["still listed ", (_, reply) => sentences(reply).some((s) => /\bcontents\b/iu.test(s) && /\bstill\b|\b(?:lists?|names?|shows?|mentions?)\b/iu.test(s))],
  ["counting on ", (_, reply) => sentences(reply).some((s) => RUNS_ON.test(s) && !/\b(?:not|no|never|without)\b|n't\b/iu.test(s))],
  ["stand-ins ", saysGaps],
  ["lost zeros ", (_, reply) => sentences(reply).some((s) => /\bzeros?\b/iu.test(s) && NO_ZEROS.test(s))],
  ["answers emptied ", (_, reply) => sentences(reply).some((s) => NO_ANSWER.test(s) && LEFT_EMPTY.test(s))],
  ["password gone", (_, reply) => /\b(?:passwords?|(?:un|de|not |no longer )(?:locked|protected|encrypted|crypted))\b/iu.test(reply)],
  ["prompt ", (words, reply) => reply.includes(words)],
  ["answers prompt ", (words, reply) => reply.includes(words)],
  // A row's cells: a page with nothing on it is a fault, whatever the reply says of blanks.
  ["blank ", (at, reply) => !/^page \d+$/u.test(at) && EMPTY.test(reply)],
];

/** Whether `reply` tells the person already what the finding or the fault with this key says. */
export const isTold = ({ key, rows, gone, apart }: Pick<Finding, "key" | "rows" | "gone" | "apart">, reply: string): boolean =>
  (rows !== undefined && saysLacking(rows, reply)) ||
  (apart !== undefined && saysApart(apart, reply)) ||
  TOLD.some(([start, says]) => {
    const said = key.replace(/^untrue /u, "");
    return said.startsWith(start) && says(said.slice(start.length), reply, gone);
  });
