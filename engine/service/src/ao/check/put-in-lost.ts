// What a person put into a document by hand that is no line of its text, a note, a picture or a chart, and that a version
// made after has not; and what a check of that version says of a loss that is named already.
import type { Lines } from "./lines.ts";
import { emptiedSaid } from "./pdf-answers.ts";
import { signedIn, signedKey } from "./signed.ts";
import { goneSaid, isNote, keyOf, type Finding, type Thing, type ThingKind } from "./things.ts";

const PUT_IN: ReadonlySet<ThingKind> = new Set(["note", "comment", "picture", "chart"]);
export const isPutIn = (t: Thing): boolean => PUT_IN.has(t.kind);

const idOf = (t: Thing): string => `${keyOf([t])} ${t.place}`;
const idsOf = (things: readonly Thing[]): ReadonlySet<string> => new Set(things.map(idOf));

/** The things of `b` that `a`, the document before, had not, and that `c`, the one after, has nowhere. */
export function putInAndLost<R>(kind: Lines<R>, a: R, b: R, c: R): Thing[] {
  const put = kind.gone(b, a, { cutToo: true });
  if (put.length === 0) return [];
  const gone = idsOf(kind.gone(b, c, { cutToo: true, notesByWords: true }));
  const lost = put.filter((t) => gone.has(idOf(t)));
  if (lost.length === 0) return [];
  // What went with the words it stood in was cut with them, unless those are the person's own too.
  const [alone, among] = [idsOf(kind.gone(b, c, { notesByWords: true })), idsOf(kind.gone(b, a))];
  return lost.filter((t) => alone.has(idOf(t)) || !among.has(idOf(t)));
}

/** The things of `a` that `b`, the document after, has not, and that `c`, the one after that, has again. */
export function takenOutAndBack<R>(kind: Lines<R>, a: R, b: R, c: R): Thing[] {
  const out = kind.gone(a, b);
  if (out.length === 0) return [];
  const back = idsOf(kind.gone(c, b));
  return out.filter((t) => back.has(idOf(t)));
}

const flat = (text: string): string => text.replace(/\s+(?:\|\s+)?/gu, " ").trim();
/** A thing by what it is, whatever its slide or sheet is called by now. */
const thingPlace = (t: Pick<Thing, "kind" | "same">): string => `the ${t.kind} ${t.same}`;
/** The places of a thing whose loss is named, as a check of the same loss knows them; a note's words under another's name are one. */
export const placesOfThing = (t: Thing): string[] => [thingPlace(t), ...(isNote(t) ? [signedKey(flat(t.words))] : [])];

/** The things of which lost lines were part, a table or a box of words, and the sheets that are gone whole. */
export function placesOfLines(lost: readonly Thing[], lines: readonly { readonly at: string; readonly places: readonly string[] }[], whole: ReadonlySet<string>): string[] {
  const sheets = [...whole].flatMap((name) => /^sheet "(.*)"$/su.exec(name)?.[1] ?? []).map((same) => thingPlace({ kind: "sheet", same }));
  const named = lost.filter((t) => !isPutIn(t) && lines.some((l) => l.at === t.home && l.places.some((p) => flat(p) !== "" && flat(t.words).includes(flat(p)))));
  return [...sheets, ...named.map(thingPlace)];
}

/** What a check found, less what is lost in the places `told`, of which that is said already. */
export function lessTold(found: readonly Finding[], told: ReadonlySet<string>): Finding[] {
  if (told.size === 0) return [...found];
  return found.flatMap((f) => {
    if (f.emptied !== undefined) return emptiedSaid(f.emptied.filter((e) => !told.has(e.place)));
    if (f.gone?.some((t) => told.has(thingPlace(t))) === true) return goneSaid(f.gone.filter((t) => !told.has(thingPlace(t))));
    const words = signedIn(f);
    return (words !== null && told.has(signedKey(flat(words)))) || f.places?.every((p) => told.has(p)) === true ? [] : [f];
  });
}
