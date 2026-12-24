// What a reply says already of what a check finds: a thing a change took out on purpose is no news to a person who is
// told that it went, nor are words left open to one who is told that they are.
import { KINDS, type Finding, type ThingKind } from "./things.ts";

const WENT = /\b(?:remov(?:e|ed|es|ing)|delet(?:e|ed|es|ing)|dropp?(?:ed|s|ing)?|cut|cleared|stripped|(?:took|taken|takes?|left) (?:\S+ ){0,4}out|gone|no longer)\b/iu;
const NOT = /\b(?:not|no|never|nothing|none|kept|keeps?)\b|n't\b/iu;

const sentences = (reply: string): string[] => reply.split(/(?<=[.!?;])\s+|\n/u);

/** The kinds of the things that `gone <kind> <words>|<kind> <words>` names. */
function kindsOf(things: string): ThingKind[] {
  const kinds = (Object.keys(KINDS) as ThingKind[]).toSorted((a, b) => b.length - a.length);
  return things.split("|").flatMap((t) => kinds.find((k) => t.startsWith(`${k} `)) ?? []);
}

/** What else a person calls a kind. */
const ALSO: Readonly<Partial<Record<ThingKind, string>>> = {
  ...{ sheet: "|tab|worksheet", picture: "|image|photo|logo", chart: "|graph", diagram: "|smartart", note: "|comment", comment: "|note" },
  ...{ "tracked change": "|suggestion|revision", "drop-down": "|dropdown", "colour rule": "|conditional format(?:ting)?" },
};
/** A kind as a reply would write it: `speaker notes` and `footnote` as "notes" and "note" too, one or several. */
const nameOf = (kind: ThingKind): string => `(?:${kind.replace(/^speaker /u, "").replace(/^(?:foot|end)(?=note)/u, "(?:foot|end)?").replace(/s$/u, "")}${ALSO[kind] ?? ""})(?:e?s)?\\b`;
const named = (kind: ThingKind): RegExp => new RegExp(`\\b${nameOf(kind)}`, "iu");
/** Kinds that a reply speaks of as had or not; "has no page numbers" says nothing of a page. */
const HAD: ReadonlySet<ThingKind> = new Set(["tracked change", "comment", "note", "speaker notes", "footnote", "endnote", "picture", "drop-down", "link", "macros"]);
/** "The copy has no comments", "without the drop-downs", "accepted, and no tracked changes or comments left". */
const hasNone = (kind: ThingKind): RegExp =>
  new RegExp(`\\b(?:(?:has|have|holds?|contains?|with) no|without(?: any| the)?) (?:\\w+ )?${nameOf(kind)}|\\bno (?:\\w+ )?${nameOf(kind)}[^.;:]{0,30} (?:left(?! out)|remain(?:s|ing)?)\\b`, "iu");

/** Whether `reply` says of each of these kinds that `did` was done with it, in a sentence that denies nothing. */
function saysOf(kinds: readonly ThingKind[], did: RegExp, reply: string): boolean {
  const says = sentences(reply).filter((s) => did.test(s) && !NOT.test(s.replace(/no longer/giu, "")));
  return kinds.length > 0 && kinds.every((k) => says.some((s) => named(k).test(s)));
}
const saysGone = (things: string, reply: string): boolean => {
  const kinds = kindsOf(things);
  return kinds.length > 0 && kinds.every((k) => saysOf([k], WENT, reply) || (HAD.has(k) && hasNone(k).test(reply)));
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
/** Whether a reply names each of these gaps, as it stands or by all its words: "[support line number]", "the support line number is not in the file". */
function saysGaps(gaps: string, reply: string): boolean {
  const said = reply.toLowerCase();
  return gaps.toLowerCase().split("|").every((g) => {
    const words = g.replace(/^\[|\]$/gu, "").trim();
    return g.startsWith("[") && (said.includes(g) || (words.split(/\s+/u).length >= TELLING && said.includes(words)));
  });
}

/** Something that is not there or not known: "has no supplier price", "the date is missing". */
const LACKS = /\b(?:no|not|none|without|missing|unknown|lacks?|need(?:s|ed)?)\b|n't\b/iu;
/** Whether a reply says of each row, by a name of two words or more in it, that something of it is not there. */
const saysLacking = (rows: readonly (readonly string[])[], reply: string): boolean => {
  const said = sentences(reply.toLowerCase()).filter((s) => LACKS.test(s));
  return rows.length > 0 && rows.every((texts) => texts.some((t) => /\p{L}\S*\s+\S*\p{L}/u.test(t.trim()) && said.some((s) => s.includes(t.trim().toLowerCase()))));
};

const EMPTY = /\b(?:empty|blank|unfilled|still open|left open)\b/iu;

/** One number after another over all the headings of a text: "numbered 1 to 6 straight through", "the numbers run on". */
const RUNS_ON = /\b(?:number\w*|counts?|counting)\b.*(?:\b(?:straight|right) through\b|\bthroughout\b|\bcontinu|\bconsecutive|\bruns? (?:on|across|through)\b|\bacross\b)|(?:\bcontinuous(?:ly)?|\bconsecutive(?:ly)?|\brun(?:s|ning)?(?: on)?) .*\bnumber|\b1 (?:to|through|–|-) ?\d+ (?:\w+ )?(?:across|through|over)\b/iu;

/** By what a finding's key starts with, whether the reply says of the rest what the finding says. */
const TOLD: readonly (readonly [string, (rest: string, reply: string) => boolean])[] = [
  ["gone ", saysGone],
  ["by hand gone ", saysDone],
  ["notes left ", (_, reply) => saysOf(["speaker notes"], new RegExp(`${WENT.source}|\\bleft (?:behind|out)\\b`, "iu"), reply)],
  ["not joined in ", saysAll],
  ["typed totals ", (_, reply) => /\b(?:typed|fixed|static|plain|hard-?coded) (?:\w+ ){0,2}(?:numbers?|values?|figures?|totals?)\b/iu.test(reply)],
  ["still open ", saysOpen],
  ["counting on ", (_, reply) => sentences(reply).some((s) => RUNS_ON.test(s) && !/\b(?:not|no|never|without)\b|n't\b/iu.test(s))],
  ["stand-ins ", saysGaps],
  ["prompt ", (words, reply) => reply.includes(words)],
  ["answers prompt ", (words, reply) => reply.includes(words)],
  // A row's cells: a page with nothing on it is a fault, whatever the reply says of blanks.
  ["blank ", (at, reply) => !/^page \d+$/u.test(at) && EMPTY.test(reply)],
];

/** Whether `reply` tells the person already what the finding or the fault with this key says. */
export const isTold = ({ key, rows }: Pick<Finding, "key" | "rows">, reply: string): boolean =>
  (rows !== undefined && saysLacking(rows, reply)) ||
  TOLD.some(([start, says]) => {
    const said = key.replace(/^untrue /u, "");
    return said.startsWith(start) && says(said.slice(start.length), reply);
  });
