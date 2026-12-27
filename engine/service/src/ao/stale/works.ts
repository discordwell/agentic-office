// Works that a text cites and its list of references: "[2]" where a new entry pushed the work that was 2 to 3, a number
// or a name and year that the list has no entry for, and an entry that no sentence cites any more. Certain where every
// citation had its entry before, and, for the last, where every entry had its citation.
import type { Place } from "./places.ts";

const LIST = /^(?:(?:\d+(?:\.\d+)*|\p{Lu})[.)]?\s+)?(?:references?(?: list)?|list of references|bibliography|works cited|literature(?: cited)?|literatur(?:verzeichnis)?|quellen(?:verzeichnis)?|bibliographie|références(?: bibliographiques)?|referencias(?: bibliográficas)?|bibliografía|referanser|referenser|litteratur(?:liste)?|källor|bibliografia)\s*:?\s*$/iu;
/** Fewer entries, or fewer citations, than these are no system that a text keeps to. */
const [ENTRIES, CITES] = [3, 3];
const YEAR = String.raw`(?:1[5-9]|20)\d\d[a-z]?`;

interface Entry {
  readonly place: Place;
  /** The number it stands under; null in a list by names. */
  readonly number: string | null;
  readonly words: string;
}
interface List {
  readonly name: string;
  readonly entries: readonly Entry[];
  readonly numbered: boolean;
}
/** A list of references: the places under its heading as far as the next one. */
function listIn(places: readonly Place[]): List | null {
  const read = places.filter((p) => p.kind !== "unseen" && p.kind !== "running" && p.text.trim() !== "");
  const [at, ...more] = read.flatMap((p, k) => (p.cells === undefined && LIST.test(p.text) ? [k] : []));
  const head = at === undefined ? undefined : read[at];
  if (at === undefined || head === undefined || more.length > 0) return null;
  const rest = read.slice(at + 1);
  const next = rest.findIndex((p) => p.kind === "head" || p.kind === "aside" || p.cells !== undefined || (p.slide !== undefined && p.slide !== head.slide));
  const entries = rest.slice(0, next < 0 ? undefined : next).map((place): Entry => {
    const typed = /^\s*(?:\[(?<a>\d{1,3})\]|(?<b>\d{1,3})[.)])\s+/u.exec(place.text);
    const number = typed?.groups?.["a"] ?? typed?.groups?.["b"] ?? (/^\d{1,3}$/u.test(place.mark ?? "") ? (place.mark ?? null) : null);
    return { place, number, words: place.text.slice(typed?.[0].length ?? 0).replace(/\s+/gu, " ").trim() };
  });
  const numbers = entries.flatMap((e) => (e.number === null ? [] : [e.number]));
  if (entries.length < ENTRIES || (numbers.length > 0 && (numbers.length < entries.length || new Set(numbers).size < numbers.length))) return null;
  return { name: head.text.trim().replace(/\s*:$/u, ""), entries, numbered: numbers.length > 0 };
}

interface Cite {
  readonly place: Place;
  readonly at: number;
  readonly shows: string;
  /** The number; or the first author's name and the year. */
  readonly number: string | null;
  readonly name: string;
  readonly year: string;
}
const NUMBERS = String.raw`\d{1,3}(?:\s*[,;–-]\s*\d{1,3})*`;
/** Words with a capital that start a sentence or name a time, and no author. */
const NOBODY = "January|February|March|April|May|June|July|August|September|October|November|December|Spring|Summer|Autumn|Winter|Since|In|By|From|Until|About|Year|As|The|See|But|And|While|Although|Following|Like|Both|Also|After|Before|With|For|On|At|To|Unlike|Similarly|However|Later|Earlier|Here";
const NAME = String.raw`(?!(?:${NOBODY})(?![\p{L}’'-]))\p{Lu}[\p{L}’'-]*`;
const NAMES = String.raw`(?<name>${NAME}(?:(?: (?:and|of|for|the|de|van|von|der))* ${NAME}){0,5})(?: \[\p{Lu}+\])?(?:(?:, ${NAME})*,? (?:and|&|und|et|y|og|och) ${NAME}|,? et al\.?|,? m\. fl\.)?`;
const YEARS = String.raw`(?<years>${YEAR}(?:, ${YEAR})*)`;
const BEHIND = new RegExp(String.raw`(?<![\p{L}\d])${NAMES}(?:['’]s)? \(${YEARS}(?:, [^()]{1,20})?\)`, "gu");
const INSIDE = new RegExp(String.raw`^\s*(?:see(?: also)?|e\.g\.,?|cf\.|siehe|vgl\.)?\s*${NAMES},? ${YEARS}(?:, (?:pp?\.|S\.|ch\.|sec\.)? ?[\d–-]+)?\s*$`, "u");

/** A row of numbers in brackets as single ones: "1, 3–5" is 1, 3, 4, 5. */
const single = (s: string): string[] =>
  s.split(/[,;]/u).flatMap((part) => {
    const [from = 0, to = from] = part.split(/[–-]/u).map((n) => Number(n.trim()));
    return to < from || to - from > 30 ? [] : Array.from({ length: to - from + 1 }, (_, k) => String(from + k));
  });

function byNumber(places: readonly Place[], open: "[" | "("): Cite[] {
  const all = new RegExp(open === "[" ? String.raw`\[(${NUMBERS})\]` : String.raw`(?<=\S )\((${NUMBERS})\)`, "gu");
  return places.flatMap((place) => {
    const found = [...place.text.matchAll(all)].flatMap((m) => single(m[1] ?? "").map((number): Cite => ({ place, at: m.index, shows: m[0], number, name: "", year: "" })));
    // "(1) the deck, (2) the piles" counts its own points.
    const own = open === "(" && found.length > 1 && found.every((c, k) => c.number === String(k + 1));
    return own ? [] : found;
  });
}
const byName = (places: readonly Place[]): Cite[] =>
  places.flatMap((place) => {
    const cite = (g: Readonly<Record<string, string | undefined>> | undefined, at: number, shows: string): Cite[] => (g?.["years"] ?? "").split(", ").map((year) => ({ place, at, shows, number: null, name: g?.["name"] ?? "", year }));
    const behind = [...place.text.matchAll(BEHIND)].flatMap((m) => cite(m.groups, m.index, m[0]));
    const inside = [...place.text.matchAll(/\(([^()]{6,240})\)/gu)].flatMap((m) => {
      const parts = (m[1] ?? "").split(";").map((part) => ({ part, g: INSIDE.exec(part)?.groups }));
      return parts.every((p) => p.g !== undefined) ? parts.flatMap(({ part, g }) => cite(g, m.index, parts.length === 1 ? m[0] : part.trim())) : [];
    });
    return [...behind, ...inside];
  });

/** Whether an entry is the work that a name and a year cite. */
const isOf = ({ words }: Entry, { name, year }: Pick<Cite, "name" | "year">): boolean =>
  begins(words, name) && new RegExp(`(?<!\\d)${year}(?![\\p{L}\\d])`, "u").test(words);
/** Its first author, or the body that wrote it, stands before its year. */
const begins = (words: string, name: string): boolean => {
  const before = words.slice(0, new RegExp(YEAR, "u").exec(words)?.index ?? 60).toLowerCase();
  return name.toLowerCase().split(/ (?:and|und|et|y|og|och|&) /u).every((part) => before.includes(part));
};

export interface Read {
  readonly list: List;
  readonly cites: readonly Cite[];
  readonly entryOf: (c: Cite) => Entry | undefined;
}
export function readIn(places: readonly Place[], open?: "[" | "("): Read | null {
  const list = listIn(places);
  if (list === null) return null;
  const own = new Set(list.entries.map((e) => e.place.id));
  const texts = places.filter((p) => !own.has(p.id) && p.kind !== "unseen" && p.kind !== "running");
  if (!list.numbered) return { list, cites: byName(texts), entryOf: (c) => list.entries.find((e) => isOf(e, c)) };
  const entryOf = (c: Cite): Entry | undefined => list.entries.find((e) => e.number === c.number);
  const [square, round] = [byNumber(texts, "["), byNumber(texts, "(")];
  return { list, cites: (open ?? (square.length > 0 ? "[" : "(")) === "[" ? square : round, entryOf };
}

/** Whether two entries are one work, one of them perhaps put right: its first word and its year, or most of its words. */
function same(a: Entry, b: Entry): boolean {
  if (a.words === b.words) return true;
  const [x, y] = [a, b].map((e) => new Set(e.words.toLowerCase().match(/[\p{L}\d]{3,}/gu) ?? [])) as [Set<string>, Set<string>];
  const both = [...x].filter((w) => y.has(w)).length;
  return both * 2 > Math.max(x.size, y.size);
}

export interface WorkOff {
  readonly kind: "moved" | "without" | "uncited";
  readonly place: Place;
  readonly at: number;
  readonly shows: string;
  /** What is seen, after the words that show it. */
  readonly seen: string;
  readonly fix: string;
}
/** The citations of a sentence, each bracket's together. */
const bracketsOf = (cites: readonly Cite[]): Cite[][] => [...Map.groupBy(cites, (c) => c.at).values()];
const start = (words: string): string => `"${words.length <= 48 ? words : `${words.slice(0, 46).replace(/\s\S*$/u, "")} …`}"`;
const more = (n: number): string => (n === 0 ? "" : `; the same goes for ${n} more citation${n === 1 ? "" : "s"}`);

export function worksAstray(before: readonly Place[], after: readonly Place[]): WorkOff[] {
  const was = readIn(before);
  if (was === null || was.cites.length < CITES || was.cites.some((c) => was.entryOf(c) === undefined)) return [];
  const isSquare = was.cites.some((c) => c.shows.startsWith("["));
  const now = readIn(after, was.list.numbered ? (isSquare ? "[" : "(") : undefined);
  if (now === null || now.list.numbered !== was.list.numbered) return [];
  const name = `"${now.list.name}"`;
  const olds = Map.groupBy(was.cites, (c) => c.place.id);
  const news = Map.groupBy(now.cites, (c) => c.place.id);
  const still = (e: Entry): Entry | undefined => now.list.entries.find((x) => same(e, x));

  const moved = now.cites.flatMap((c) => {
    if (c.number === null) return [];
    const [had, cites] = [olds.get(c.place.id) ?? [], news.get(c.place.id) ?? []];
    const [hads, brackets] = [bracketsOf(had), bracketsOf(cites)];
    const here = brackets.findIndex((b) => b.includes(c));
    // Bracket for bracket where the sentence has as many as it had; else any of the same number.
    const one = hads.length === brackets.length ? hads[here]?.filter((o) => o.shows === c.shows) : had;
    const old = one?.find((o) => o.number === c.number);
    const [work, has] = [old === undefined ? undefined : was.entryOf(old), now.entryOf(c)];
    if (work === undefined) return [];
    const to = still(work)?.number ?? null;
    // A work new to the list in the place of one that is gone from it was put there in its stead.
    if (has === undefined ? to === null : same(work, has) || (to === null && !was.list.entries.some((e) => same(e, has)))) return [];
    // The numbers went along where the same works are cited by others.
    const [before, after] = hads.length === brackets.length ? [one ?? [], brackets[here] ?? []] : [had, cites];
    const isIn = (list: readonly Cite[], by: Read, e: Entry): boolean => list.some((o) => { const x = by.entryOf(o); return x !== undefined && same(x, e); });
    const along = hads.length === brackets.length
      ? before.every((o) => { const x = was.entryOf(o); return x !== undefined && isIn(after, now, x); })
      : has !== undefined && (isIn(before, was, has) || isIn(after, now, work));
    return along ? [] : [{ c, work, has, to }];
  });
  const [first] = moved;
  const steps = [...new Map(moved.map((m) => [m.c.number, m.to] as const))].filter(([, to]) => to !== null).sort(([a], [b]) => Number(a) - Number(b));
  const astray: WorkOff[] = first === undefined ? [] : [{
    kind: "moved", place: first.c.place, at: first.c.at, shows: first.c.shows,
    seen: `cited ${start(first.work.words)}, ${first.has === undefined ? `which ${name} has under ${first.to ?? ""} now` : `and ${name} has ${start(first.has.words)} under ${first.c.number} now`}${more(moved.length - 1)}`,
    fix: steps.length === 0 ? `Cite the works that are meant, by the numbers that ${name} has now` : `Give each citation the number its work has now: ${steps.slice(0, 6).map(([n, to]) => `${n} is ${to ?? ""}`).join(", ")}${steps.length > 6 ? " and so on" : ""}`,
  }];

  const bare = now.cites.filter((c) => now.entryOf(c) === undefined && !moved.some((m) => m.c === c));
  const [lone] = bare;
  const other = lone === undefined || lone.number !== null ? undefined : now.list.entries.find((e) => begins(e.words, lone.name));
  const gone = lone === undefined ? undefined : was.entryOf(lone);
  const without: WorkOff[] = lone === undefined ? [] : [{
    kind: "without", place: lone.place, at: lone.at, shows: lone.shows,
    seen: `has no entry in ${name}${other !== undefined ? `, which has ${start(other.words)}` : gone !== undefined && still(gone) === undefined ? `: ${start(gone.words)} is gone from it` : ""}${more(bare.length - 1)}`,
    fix: other !== undefined ? "Make the two agree by the work itself" : `Put the work into ${name}, or, where nobody gave its particulars, name it in your reply`,
  }];

  const isCited = (by: Read): ((e: Entry) => boolean) => { const cited = new Set(by.cites.map((c) => by.entryOf(c)?.place.id)); return (e) => cited.has(e.place.id); };
  // Where the numbers are off, which work each of them means is said above.
  const idle = astray.length > 0 || bare.length > 0 || !was.list.entries.every(isCited(was)) ? [] : now.list.entries.filter((e) => !isCited(now)(e));
  const [unread] = idle;
  const isOld = unread !== undefined && was.list.entries.some((e) => same(e, unread));
  const uncited: WorkOff[] = unread === undefined ? [] : [{
    kind: "uncited", place: unread.place, at: 0, shows: start(unread.words).slice(1, -1),
    seen: `stands in ${name}, and no sentence cites it${isOld ? " any more" : ""}${idle.length === 1 ? "" : `; nor ${idle.length === 2 ? "1 more entry" : `${idle.length - 1} more entries`}`}`,
    // Somebody wanted a work that is new to the list there, be it for further reading.
    fix: isOld ? `Take it out of ${name}${now.list.numbered ? " and number the rest anew, in the text too" : ""}, or cite it where it belongs` : "Cite it where it belongs, or name it in your reply as not cited",
  }];
  return [...astray, ...without, ...uncited];
}
