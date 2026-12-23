// What a reply says already of what a check finds: a thing a change took out on purpose is no news to a person who is
// told that it went, nor are words left open to one who is told that they are.
import { KINDS, type ThingKind } from "./things.ts";

const WENT = /\b(?:remov(?:e|ed|es|ing)|delet(?:e|ed|es|ing)|dropp?(?:ed|s|ing)?|cut|cleared|stripped|(?:took|taken|takes?|left) (?:\S+ ){0,4}out|gone|no longer)\b/iu;
const NOT = /\b(?:not|no|never|nothing|none|kept|keeps?)\b|n't\b/iu;

const sentences = (reply: string): string[] => reply.split(/(?<=[.!?;])\s+|\n/u);

/** The kinds of the things that `gone <kind> <words>|<kind> <words>` names. */
function kindsOf(things: string): ThingKind[] {
  const kinds = (Object.keys(KINDS) as ThingKind[]).toSorted((a, b) => b.length - a.length);
  return things.split("|").flatMap((t) => kinds.find((k) => t.startsWith(`${k} `)) ?? []);
}

/** A kind as a reply would write it: `speaker notes` and `footnote` as "notes" and "note" too, one or several. */
const named = (kind: ThingKind): RegExp =>
  new RegExp(`\\b${kind.replace(/^speaker /u, "").replace(/^(?:foot|end)(?=note)/u, "(?:foot|end)?").replace(/s$/u, "")}(?:e?s)?\\b`, "iu");

/** Whether `reply` says of each of these things that it was taken out, in a sentence that denies nothing. */
function saysGone(things: string, reply: string): boolean {
  const kinds = [...new Set(kindsOf(things))];
  const says = sentences(reply).filter((s) => WENT.test(s) && !NOT.test(s.replace(/no longer/giu, "")));
  return kinds.length > 0 && kinds.every((k) => says.some((s) => named(k).test(s)));
}

const LONG: Readonly<Record<string, string>> = { TBC: "to be confirmed", TBD: "to be (?:decided|defined|determined)", TBA: "to be (?:agreed|announced|advised)" };
const saysOpen = (words: string, reply: string): boolean =>
  words.split("|").every((w) => new RegExp(`\\b(?:${w}|${LONG[w] ?? w})\\b`, "iu").test(reply));

const EMPTY = /\b(?:empty|blank|unfilled|still open|left open)\b/iu;

/** By what a finding's key starts with, whether the reply says of the rest what the finding says. */
const TOLD: readonly (readonly [string, (rest: string, reply: string) => boolean])[] = [
  ["gone ", saysGone],
  ["still open ", saysOpen],
  ["prompt ", (words, reply) => reply.includes(words)],
  ["answers prompt ", (words, reply) => reply.includes(words)],
  // A row's cells: a page with nothing on it is a fault, whatever the reply says of blanks.
  ["blank ", (at, reply) => !/^page \d+$/u.test(at) && EMPTY.test(reply)],
];

/** Whether `reply` tells the person already what the finding or the fault with this key says. */
export const isTold = ({ key }: { readonly key: string }, reply: string): boolean =>
  TOLD.some(([start, says]) => {
    const said = key.replace(/^untrue /u, "");
    return said.startsWith(start) && says(said.slice(start.length), reply);
  });
