// A number in words that counts what a list or a table holds, "these twelve rules", "the three options below", once a
// save put an item in or took one out. Certain where the number was the count before, the words speak of what the list
// holds, by its heading, its first column or the line above it, and the count is another now.
import { SMALL_WORDS } from "../../core/index.ts";
import { stem, tells } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";

/** Two to twenty in each language; the last ones where the language's words run on. */
const NUMBERS: readonly (readonly string[])[] = [
  "two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen twenty",
  "zwei drei vier fünf sechs sieben acht neun zehn elf zwölf dreizehn vierzehn fünfzehn",
  "deux trois quatre cinq six sept huit neuf dix onze douze treize quatorze quinze",
  "dos tres cuatro cinco seis siete ocho nueve diez once doce trece catorce quince",
  "dois três quatro cinco seis sete oito nove dez onze doze treze catorze quinze",
  "due tre quattro cinque sei sette otto nove dieci undici dodici tredici quattordici quindici",
  "twee drie vier vijf zes zeven acht negen tien elf twaalf dertien veertien vijftien",
  "två tre fyra fem sex sju åtta nio tio elva tolv tretton fjorton femton",
  "to tre fire fem seks syv otte ni ti elleve tolv tretten fjorten femten",
  "to tre fire fem seks sju åtte ni ti elleve tolv tretten fjorten femten",
  "dwa trzy cztery pięć sześć siedem osiem dziewięć dziesięć jedenaście dwanaście trzynaście czternaście piętnaście",
].map((l) => l.split(" "));
/** Two, and all of them, in one word; and what makes it say no such thing: "both boats and oars". */
const BOTH_WORDS = "both(?: (?:of )?(?:the|these|those|our))?|beide[nr]?|amb[oa]s|entramb[ei]|båda|begge|oba|obie|obydwa";
const BOTH = new RegExp(`^(?:${BOTH_WORDS})$`, "iu");
const AND = /^(?:and|or|as|und|oder|sowie|y|o|e|ou|en|of|och|eller|og|i|oraz|lub)$/iu;
const WORDS = [...new Set(NUMBERS.flat())].sort((a, b) => b.length - a.length).join("|");
/** A number and up to three words after it: the number counts one of them. */
const COUNTED = new RegExp(
  `(?<![\\p{L}\\p{N}.,/-])(?<n>${WORDS}|1?\\d|20|${BOTH_WORDS})(?<of>(?:[ \\u00a0]\\p{L}[\\p{L}’'-]*){1,3})`,
  "giu",
);
/** The same with the word right after it alone, so that no count hides the next one: "three bells and three lamps". */
const NUMBER = new RegExp(`(?<![\\p{L}\\p{N}.,/-])(?<n>${WORDS}|1?\\d|20)(?=[ \\u00a0](?<of>\\p{L}[\\p{L}’'-]*))`, "giu");
/** What a count of all of them stands behind: nothing, "the", "these", "all", "following" and their like. */
const ALL =
  /(?:^|[.!?:;]\s+|(?<!\p{L})(?:the|these|those|all|our|following|has|have|are|die|diese[rn]?|alle[rn]?|den|folgende[nr]?|unsere|les|ces|nos|los|las|estos|estas|nuestr[oa]s|os|as|estes|estas|nossos|i|gli|le|questi|queste|de|deze|alle|onze|de|dessa|våra|disse|vores|våre|te|wszystkie)(?: (?:following|folgenden|suivant(?:e)?s|siguientes|seguintes|seguenti|volgende|följande|følgende))?\s+)$/iu;
/** What says that a sentence leads to what stands under it. */
const LEADS =
  /(?<!\p{L})(?:below|following|as follows|these|folgend|unten|diese|suivant|ci-dessous|siguiente|abajo|seguinte|abaixo|seguent|sotto|volgend|hieronder|följande|nedan|følgende|nedenfor|poniż|następuj)|:\s*$/iu;
/** What a number before it measures and does not count. */
const UNITS =
  /^(?:days?|weeks?|months?|years?|hours?|minutes?|seconds?|pounds?|euros?|percent|per|times|metres?|meters?|miles?|kilos?|litres?|tage?n?|wochen?|monate?n?|jahre?n?|stunden?|minuten?|jours?|semaines?|mois|ans?|heures?|días?|semanas?|mes(?:es)?|años?|horas?|dias?|anos?|giorn[oi]|settiman[ae]|or[ae]|dagen?|weken|maand(?:en)?|uur|jaar|veckor?|månad(?:er)?|dager?|uger?|timer?|dni|tygodni[ae]?|or|and|of|to)$/iu;

const valueOf = (n: string): number => {
  if (/^\d/u.test(n)) return Number(n);
  if (BOTH.test(n)) return 2;
  const at = NUMBERS.map((l) => l.indexOf(n.toLowerCase())).find((k) => k >= 0);
  return at === undefined ? 0 : at + 2;
};

/** What the lines of a list are called. */
const POINTS = /^(?:things|steps|points|reasons|ways|actions|tasks|questions|aims|goals|priorities|risks|lessons|ideas|rules|options|decisions|changes|tips|facts|asks|jobs)$/iu;

interface Run {
  /** The items or the rows it counts. */
  readonly ids: readonly string[];
  /** The place right above it. */
  readonly lead: Place | null;
  /** The heading over it, and what names what it holds: that heading's words and its first label. */
  readonly head: Place | null;
  readonly of: ReadonlySet<string>;
}

const TOTAL = /(?<!\p{L})(?:total|totals|sum|summe|gesamt\p{L}*|somme|suma|totale|totaal|totalt|razem|i alt)(?!\p{L})/iu;
/** The first letters words of one kind share: "sites" and "Site", "rules" and "rule". */
const kind = (word: string): string => stem(word).replace(/(?<=\p{L}{3})(?:e?s|e|n|r)$/u, "");
const kindsIn = (text: string): string[] => (text.match(/\p{L}{3,}/gu) ?? []).filter(tells).map(kind);

/** The lists and the tables of the places, each with what it holds. */
function runsIn(places: readonly Place[]): Run[] {
  const out: Run[] = [];
  let head: Place | null = null;
  for (let i = 0; i < places.length; i++) {
    const p = places[i];
    if (p === undefined) continue;
    if (p.kind === "head") head = p;
    const lead = places[i - 1] ?? null;
    const same = (q: Place | undefined): boolean =>
      q !== undefined && (p.cells !== undefined ? q.table === p.table && q.cells !== undefined : q.item !== undefined && q.cells === undefined && q.list === p.list);
    if (p.cells === undefined && p.item === undefined) continue;
    let end = i;
    while (same(places[end + 1])) end++;
    const all = places.slice(i, end + 1);
    const [first] = all;
    const held =
      p.cells !== undefined
        ? all.slice(1).filter((r) => (r.cells?.[0] ?? "").trim() !== "" && !TOTAL.test(r.cells?.[0] ?? ""))
        : all.filter((r) => r.item === Math.min(...all.map((x) => x.item ?? 0)));
    out.push({
      ids: held.map((r) => r.id),
      lead: lead?.cells === undefined ? lead : null,
      head,
      of: new Set([...kindsIn(head?.text ?? ""), ...kindsIn(first?.cells?.[0] ?? "")]),
    });
    i = end;
  }
  return out;
}

export interface Miscounted {
  readonly place: Place;
  readonly at: number;
  readonly text: string;
  readonly was: number;
  readonly now: number;
}

interface Count {
  readonly at: number;
  readonly n: string;
  readonly of: readonly string[];
  /** Whether its words say it counts them all: "these twelve", "all three". */
  readonly all: boolean;
}

function countsIn(p: Place): Count[] {
  return [...p.text.matchAll(COUNTED)].flatMap((m) => {
    const words = (m.groups?.["of"] ?? "").trim().split(/[ \u00a0]/u);
    // The words up to the first small one: "keepers" of "three keepers of the sites".
    const small = words.findIndex((w) => SMALL_WORDS.has(w.toLowerCase()));
    const of = small < 0 ? words : words.slice(0, small);
    const [front, n] = [p.text.slice(0, m.index), m.groups?.["n"] ?? ""];
    // "Two looms run all day" may count two of three; as a title, "Two looms" counts what stands under it.
    const some = valueOf(n) === 2 && p.kind !== "head" && p.kind !== "unseen" && !/\p{L}\s+$/u.test(front);
    const isBoth = BOTH.test(n);
    const all = isBoth || (ALL.test(front) && !some);
    return UNITS.test(of[0] ?? "") || (isBoth && words.some((w) => AND.test(w))) ? [] : [{ at: m.index, n, of, all }];
  });
}

/** How many things a sentence counts in the way of `n`, in figures or in its language: "to" is two in Danish alone. */
function countedIn(sentence: string, n: string): number {
  const like = (word: string): boolean => (/^\d/u.test(n) ? /^\d/u.test(word) : NUMBERS.some((l) => l.includes(n.toLowerCase()) && l.includes(word.toLowerCase())));
  return [...sentence.matchAll(NUMBER)].filter((m) => like(m.groups?.["n"] ?? "") && !UNITS.test(m.groups?.["of"] ?? "") && !SMALL_WORDS.has((m.groups?.["of"] ?? "").toLowerCase())).length;
}

/** The words of a count that end their line, and the word right before one: "in four steps:", "the following three boats". */
const [ENDS, POINTING] = [/^(?:[ \u00a0]\p{L}[\p{L}’'-]*){1,2}\s*:?\s*$/u, /\p{L}+\s+$/u];
/** Whom a line may begin with that leads to what they want: "Three members have asked for:". */
const WHO = /^(?:people|persons?|adults?|children|guests?|members?|parties|teams?|groups?|personen|leute|mitglieder|parteien|gäste|personnes|membres|personas|pessoas|persone|personer|osoby|osób)$/iu;

/** Whether the count speaks of the run: it names what the run holds, or it leads to it, "in four steps:". A sentence that
 *  counts two things, "three bells, three lamps", says of neither how many lines tell them, and a heading's own
 *  words do not say what stands under it. */
const speaksOf = (c: Count, p: Place, run: Run): boolean => {
  const sentence = sentenceAt(p.text, c.at);
  if (countedIn(sentence, c.n) > 1) return false;
  // "Three things to do by May" over a list counts it; "Four boats" as a heading may count anything.
  if (p.id === run.head?.id) return POINTS.test(c.of[0] ?? "") && /^(?:(?:the|our|these) )?$/iu.test(p.text.slice(0, c.at));
  const leads = p.id === run.lead?.id;
  if (c.of.some((w) => run.of.has(kind(w)))) return c.all || leads;
  // "For four people you need:" and "The three parties agree as follows:" count something else, and "Three pieces of work stand out:" does not.
  const isFirst = c.at === 0 && !c.of.some((w) => WHO.test(w) || UNITS.test(w));
  const counts = isFirst || POINTS.test(c.of[0] ?? "") || ENDS.test(p.text.slice(c.at + c.n.length)) || LEADS.test(POINTING.exec(p.text.slice(0, c.at))?.[0] ?? "");
  return leads && counts && run.ids.length > 2 && LEADS.test(sentence);
};

/** A sheet's cells that stand alone in their row as lines, and its rows block by block, each between two empty rows a
 *  table of its own: a title over a list, "Dues of our 12 boats", counts it as a line over a table does. */
export function blocksOf(places: readonly Place[], rows: readonly Place[]): Place[] {
  const numberOf = (p: Place): number => Number(/[A-Z](\d+)$/u.exec(p.ats?.[0] ?? "")?.[1] ?? Number.NaN);
  const cells = new Map(places.filter((p) => p.kind === "head" || p.kind === "line").map((p) => [p.at, p]));
  let [block, last, table] = [0, Number.NaN, ""];
  return rows.flatMap((row): Place[] => {
    const filled = (row.cells ?? []).flatMap((c, k) => (c.trim() === "" ? [] : [k]));
    const alone = filled.length === 1 ? cells.get(row.ats?.[filled[0] ?? 0] ?? "") : undefined;
    const n = numberOf(row);
    if (n !== last + 1 || row.table !== table || alone !== undefined) block++;
    [last, table] = [alone === undefined ? n : Number.NaN, row.table ?? ""];
    return alone === undefined ? [{ ...row, table: `${row.table ?? ""} ${block}` }] : [{ ...alone, kind: "line" }];
  });
}

/** Each number in words that counted a list or a table before the save and does not now. */
export function miscountedIn(before: readonly Place[], after: readonly Place[]): Miscounted[] {
  const [olds, news] = [runsIn(before), runsIn(after)];
  const had = new Map(before.map((p) => [p.id, p]));
  // The counts that both texts of a place hold.
  const kept = after.flatMap((p): { readonly p: Place; readonly c: Count }[] => {
    const was = had.get(p.id);
    if (was === undefined || p.kind === "row") return [];
    const counts = countsIn(p);
    const old = counts.length === 0 ? [] : countsIn(was).map((c) => `${c.n} ${c.of.join(" ")}`);
    return counts.flatMap((c) => (old.includes(`${c.n} ${c.of.join(" ")}`) ? [{ p, c }] : []));
  });
  return olds.flatMap((run): Miscounted[] => {
    const ids = new Set(run.ids);
    const now = news.find((r) => r.ids.filter((id) => ids.has(id)).length * 2 > Math.min(run.ids.length, r.ids.length));
    if (now === undefined || run.ids.length < 2 || now.ids.length < 2 || now.ids.length === run.ids.length) return [];
    return kept.flatMap(({ p, c }): Miscounted[] => {
      if (ids.has(p.id) || valueOf(c.n) !== run.ids.length || !speaksOf(c, p, run)) return [];
      return [{ place: p, at: c.at, text: c.n, was: run.ids.length, now: now.ids.length }];
    });
  });
}
