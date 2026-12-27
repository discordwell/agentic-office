// A name beside another form of the same: "Marta Lind (marta.lind@quay.example)", "Heron Oar Society (HOS)". Where a
// save put another name there and the other form stayed, it belongs to nobody that the line names, and a letter goes to
// the wrong person. Certain of the old line, which held both; what the new form is, only the person knows.
import type { Place } from "./places.ts";

export interface NamedApart {
  readonly place: Place;
  readonly kind: "address" | "short";
  readonly at: number;
  /** The form that stayed, the name it was made of, and the one that stands there now. */
  readonly shows: string;
  readonly was: string;
  readonly now: string;
}

const ADDRESS = /(?<![\p{L}\d._%+-])(?<own>[\p{L}\d._%+-]+)@[\p{L}\d-]+(?:\.[\p{L}\d-]+)+/gu;
/** A person's name: two words or more with a capital. "Customers (customers@…)" is no person's. */
const NAME = /(?<![\p{L}\p{N}@.])\p{Lu}[\p{Ll}’']+(?:-\p{Lu}\p{Ll}+)?(?:[ \u00a0](?:\p{Lu}\.?[ \u00a0])?(?:(?:de|van|von|der|den|la|du|af)[ \u00a0])*\p{Lu}[\p{Ll}’']+(?:-\p{Lu}\p{Ll}+)?)+(?![\p{L}@])/gu;
const plain = (word: string): string => word.normalize("NFD").replace(/[^\p{L}]/gu, "").toLowerCase();
const partsOf = (name: string): string[] => name.split(/[ \u00a0-]+/u).map(plain).filter((w) => w.length > 1);
const bare = (text: string): string => text.replace(ADDRESS, (m) => " ".repeat(m.length));

/** Whether an address's own part is made of a name's words: "marta.lind", "mlind", "martal", "lind". */
function isOf(own: string, name: string): boolean {
  const words = partsOf(name);
  const [first = "", last = ""] = [words[0], words.at(-1)];
  const parts = own.toLowerCase().split(/[._%+\d-]+/u).map(plain).filter((p) => p !== "");
  const whole = parts.join("");
  return parts.includes(last) && last.length >= 3 ? parts.every((p) => p === last || p === first || first.startsWith(p)) : [first + last, last + first, first.slice(0, 1) + last, first + last.slice(0, 1)].includes(whole) || (parts.length === 1 && whole === first && first.length >= 4);
}

const wordsIn = (text: string): Set<string> => new Set(partsOf(bare(text).replace(/[^\p{L}’'-]+/gu, " ")));
/** The names of a text; of three words with a capital, "Ask Marta Lind", also the last two, and the first two. */
const namesOf = (text: string): string[] =>
  [...bare(text).matchAll(NAME)].flatMap((m) => {
    const words = m[0].split(/[ \u00a0]/u);
    return words.length < 3 ? [m[0]] : [words.slice(-2).join(" "), words.slice(0, 2).join(" "), m[0]];
  });

/** The name that came into a line in the place of `name`; null where none did. */
function cameFor(name: string, was: string, now: string): string | null {
  const [known, has] = [wordsIn(was), wordsIn(now)];
  if (partsOf(name).some((w) => has.has(w))) return null;
  return namesOf(now).find((n) => partsOf(n).length === partsOf(name).length && partsOf(n).every((w) => !known.has(w))) ?? null;
}

type Pair = readonly [was: Place, now: Place];
/** Addresses that stayed as they were where the name they are made of is another: in one line, or in all of the file. */
function addressesApart(pairs: readonly Pair[], after: readonly Place[]): NamedApart[] {
  const changed = pairs.filter(([was, now]) => was.text !== now.text);
  if (changed.length === 0) return [];
  const names = [...new Set(changed.flatMap(([was]) => namesOf(was.text)))];
  let all: Set<string> | null = null;
  const still = (): Set<string> => (all ??= new Set(after.flatMap((p) => [...wordsIn(p.text)])));
  return pairs.flatMap(([was, now]) =>
    [...now.text.matchAll(ADDRESS)].flatMap((m): NamedApart[] => {
      if (!was.text.includes(m[0])) return [];
      const own = m.groups?.["own"] ?? "";
      const said = (name: string, other: string | null): NamedApart[] => (other === null || isOf(own, other) ? [] : [{ place: now, kind: "address", at: m.index, shows: m[0], was: name, now: other }]);
      const beside = namesOf(was.text).find((n) => isOf(own, n));
      if (beside !== undefined) return said(beside, cameFor(beside, was.text, now.text));
      // The name on a line of its own: gone from the whole file, and another where it stood.
      const name = names.find((n) => isOf(own, n));
      if (name === undefined || partsOf(name).some((w) => still().has(w))) return [];
      const others = new Set(changed.filter(([w]) => w.text.includes(name)).map(([w, n]) => cameFor(name, w.text, n.text)));
      return others.size === 1 ? said(name, [...others][0] ?? null) : [];
    }),
  );
}

const SMALL: ReadonlySet<string> = new Set(["of", "and", "the", "for", "de", "la", "le", "du", "des", "et", "für", "und", "der", "&", "on", "in", "to", "at"]);
const SHORT = /[ \u00a0]\((?<short>\p{Lu}{2,6})\)/gu;

/** The words before `end` that a short form is made of, by their first letters; null where it is not. */
function spelt(text: string, end: number, short: string): { readonly at: number; readonly words: string } | null {
  const words = [...text.slice(0, end).matchAll(/[^\s(),;:"“”]+/gu)].reverse();
  let k = short.length - 1;
  for (const w of words.slice(0, short.length * 2)) {
    const isNext = w[0].slice(0, 1).toUpperCase() === short[k];
    if (isNext && (/^\p{Lu}/u.test(w[0]) || SMALL.has(w[0]))) {
      if (k === 0) return { at: w.index, words: text.slice(w.index, end).trim() };
      k--;
    } else if (!SMALL.has(w[0].toLowerCase())) return null;
  }
  return null;
}
const capitals = (words: string): string[] => words.split(/\s+/u).filter((w) => /^\p{Lu}/u.test(w));

function shortsApart(was: Place, now: Place): NamedApart[] {
  return [...now.text.matchAll(SHORT)].flatMap((m): NamedApart[] => {
    const short = m.groups?.["short"] ?? "";
    const from = was.text.indexOf(m[0]);
    if (from < 0 || was.text.indexOf(m[0], from + 1) >= 0 || now.text.indexOf(m[0], m.index + 1) >= 0) return [];
    const old = spelt(was.text, from, short);
    if (old === null || spelt(now.text, m.index, short) !== null || !/^\p{Lu}/u.test(old.words)) return [];
    // What stands there now, up to where the old line goes on alike.
    const head = was.text.slice(0, old.at);
    const other = now.text.startsWith(head) ? now.text.slice(head.length, m.index).trim() : "";
    // The same name in small letters is that name, and a PDF may be read with a space inside a word: "Quay So ciety".
    const bare = (name: string): string => name.replace(/\s+/gu, "").toLowerCase();
    if (bare(other) === bare(old.words)) return [];
    const [names, olds] = [capitals(other), capitals(old.words)];
    if (names.length === 0 || other.length > old.words.length * 2 + 12 || /[.;:]/u.test(other)) return [];
    // In another language a short form stays, "Vereinte Nationen (UN)": then the rest of the line is another, too.
    const isRest = now.text.slice(m.index) === was.text.slice(from) && (head.trim() !== "" || was.text.slice(from + m[0].length).trim().length > 3);
    if (!isRest && !names.some((w) => olds.includes(w))) return [];
    return names.length !== olds.length && !names.some((w) => olds.includes(w)) ? [] : [{ place: now, kind: "short", at: m.index + 2, shows: short, was: old.words, now: other }];
  });
}

/** Addresses and short forms that stayed beside a name that is another since the save. */
export function namedApartIn(before: readonly Place[], after: readonly Place[]): NamedApart[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const pairs = before.flatMap((was): Pair[] => { const is = now.get(was.id); return is === undefined || was.computed === true ? [] : [[was, is]]; });
  const found = [...addressesApart(pairs, after), ...pairs.flatMap(([was, is]) => (was.text === is.text ? [] : shortsApart(was, is)))];
  return [...new Map(found.map((f) => [`${f.shows} ${f.place.id}`, f])).values()];
}
