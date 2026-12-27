// A file whose name gives one version while its own pages give another: a copy named v7 whose cover still says
// "Version 5", or a file still named P2 that calls itself P4 now. Said only where the file as it was gave the version of
// its name on its pages too, so that a name with a number of its own ("Pump P2") says nothing.
import type { Place } from "./places.ts";
import { NAMES, NUMBER, versionIn, type VersionIn } from "./version.ts";

/** What the file as it was is called, and what it is called now. */
export interface FileNames {
  readonly was: string;
  readonly now: string;
}

export interface Misnamed {
  /** Whether the name is the older of the two. */
  readonly older: "name" | "pages";
  /** The version in the file's name now, and the one its pages give, as each is written. */
  readonly name: string;
  readonly pages: string;
  /** Where its pages give it. */
  readonly at: readonly { readonly place: Place; readonly at: number; readonly text: string }[];
}

const IN_NAME = new RegExp(
  `(?<![\\p{L}\\p{N}])(?:(?:${NAMES}|rev|ver|v)[ ._-]{0,2}(?<n>\\d+(?:[._]\\d{1,2}(?!\\d))*|\\p{Lu}\\d{0,2})|(?<code>[A-Z]\\d{1,2}))(?![\\p{L}\\p{N}])`,
  "gu",
);
/** The versions a file's name gives, less its ending. */
const inName = (name: string): string[] =>
  [...name.replace(/\.[^.]+$/u, "").replace(/(?<=^|\P{L})(?:v|rev|ver|version|issue|edition|draft)(?=\P{L}|\p{Lu}\b)/giu, (w) => w.toLowerCase()).matchAll(IN_NAME)].map(
    (m) => (m.groups?.["n"] ?? m.groups?.["code"] ?? "").replaceAll("_", "."),
  );

/** One form for "5", "5.0" and "05". */
const plain = (version: string): string => version.toLowerCase().replace(/(?:\.0)+$/u, "").replace(/(?<!\d)0+(?=\d)/gu, "");
/** A figure, or a letter with or without one: "5" is no other of "P2". */
const formOf = (version: string): string => (/^\d/u.test(version) ? "figure" : /\d/u.test(version) ? version.slice(0, 1).toUpperCase() : "letter");

/** A version that is a sentence or a part of its line for itself, one word before it at most: "By A. Orr. Manuscript version 7." */
const APART = new RegExp(`(?:^|[.;|·•] )(?:\\p{L}+ )?(?:${NAMES}) (?<n>${NUMBER})(?=$|[.;|·•])`, "diu");
/** "Site rules v5" in a footer or a file's title. In a slide's title it may be a thing's own. */
const SHORT = new RegExp(`(?<![\\p{L}\\p{N}])[vV]\\.? ?(?<n>\\d+(?:\\.\\d+)*)(?![\\p{L}\\p{N}]|[.,]\\p{N})`, "du");
/** A header, a footer or a property: what stands around the text. A picture's alt text may name a thing's own version. */
const isAround = (p: Place): boolean => p.kind === "running" || (p.kind === "unseen" && !/alt text/u.test(p.at));
function givenIn(place: Place): Pick<VersionIn, "text" | "at"> | null {
  const own = versionIn(place);
  if (own !== null) return own;
  if (isAround(place)) {
    const m = SHORT.exec(place.text);
    return m === null ? null : { text: m.groups?.["n"] ?? "", at: m.indices?.groups?.["n"]?.[0] ?? 0 };
  }
  if (place.kind !== "line") return null;
  const m = APART.exec(place.text);
  const text = m?.groups?.["n"] ?? "";
  return /\d/u.test(text) ? { text, at: m?.indices?.groups?.["n"]?.[0] ?? 0 } : null;
}

type Given = Misnamed["at"][number];
// Kept by the file's places, which never change once read: two questions ask for them.
const known = new WeakMap<readonly Place[], readonly Given[]>();
function givenBy(places: readonly Place[]): readonly Given[] {
  const had = known.get(places);
  if (had !== undefined) return had;
  const all = places.flatMap((place) => {
    const v = givenIn(place);
    return v === null ? [] : [{ place, at: v.at, text: v.text }];
  });
  known.set(places, all);
  return all;
}

export interface VersionsApart {
  readonly now: string;
  /** Where the file gives its new version. */
  readonly here: Given;
  /** Its headers, footers and title that give the old one still. */
  readonly left: readonly Given[];
}
/** The version that a file gives itself in its title or text was written anew, and its headers or footers give the one before. */
export function versionsApart(before: readonly Place[], after: readonly Place[]): VersionsApart | null {
  const said = new Map(givenBy(before).map((g) => [g.place.id, plain(g.text)]));
  const stands = givenBy(after);
  const here = stands.find((g) => g.place.kind !== "row" && said.has(g.place.id) && said.get(g.place.id) !== plain(g.text));
  if (here === undefined) return null;
  const was = said.get(here.place.id);
  const left = stands.filter((g) => isAround(g.place) && plain(g.text) === was && said.get(g.place.id) === was && formOf(g.text) === formOf(here.text));
  return left.length === 0 ? null : { now: here.text, here, left };
}

/** `before`, `after`: the places of the file as it was and as it is, the same ones under the same id. */
export function misnamedIn(before: readonly Place[], after: readonly Place[], names: FileNames): Misnamed | null {
  const said = new Map(givenBy(before).map((g) => [g.place.id, plain(g.text)]));
  const was = inName(names.was).find((v) => [...said.values()].includes(plain(v)));
  if (was === undefined) return null;
  const name = inName(names.now).find((v) => formOf(v) === formOf(was));
  if (name === undefined) return null;
  const stands = givenBy(after);
  // Pages that give the version of the name somewhere give others beside it, as a record of them does.
  if (stands.some((s) => plain(s.text) === plain(name))) return null;
  const at = stands.filter((s) => said.get(s.place.id) === plain(was) && formOf(s.text) === formOf(was));
  const pages = at[0]?.text ?? "";
  if (at.length === 0 || at.some((s) => plain(s.text) !== plain(pages))) return null;
  return { older: plain(name) === plain(was) ? "name" : "pages", name, pages, at };
}
