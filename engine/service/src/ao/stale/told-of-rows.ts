// What a text says of a table, a chart or a list as a whole, once a save changed what stands in it: the total or average
// of its figures, "90 loads carried", its least and its most, "from £12 a day", one that is twice another, so much more or
// more than it, a change from its first to its last, and an amount over points that made it. Certain, as each was right before; silent where the words speak of a plan or of
// what was so once.
import { digitsLike, figuresIn, halfOf, missOf, sameFigure, stem, worthOf, type FigureIn } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";
import { cents, digitsIn, isApart, labelIn, OFF } from "./sums.ts";
import { isCutDown } from "./table-columns.ts";

export interface ToldOf {
  readonly kind: "total" | "ratio" | "order" | "change" | "points" | "period";
  readonly place: Place;
  readonly at: number;
  readonly shows: string;
  readonly seen: string;
}

/** Words by which a figure need not be the table's as it is now. */
const ONCE =
  /(?<!\p{L})(?:budget\p{L}*|plan\p{L}*|target\p{L}*|limit|forecast\p{L}*|estimate\p{L}*|approved|agreed|signed|as (?:at|of)|at the (?:time|end|start)|then|once|before|former\p{L}*|previous\p{L}*|original\p{L}*|earlier|until|used to|no longer|compared|against)(?!\p{L})/iu;
const WHOLE = /(?<!\p{L})(?:totals?|in all|altogether|overall|combined|together|all (?:the )?\p{L}+)(?!\p{L})/iu;
const TOTAL = /(?<!\p{L})(?:totals?|sum|subtotal|gesamt\p{L}*|somme|suma|totale)(?!\p{L})/iu;

/** A column of a table, or a series of a chart. */
interface Column {
  readonly id: string;
  readonly isChart: boolean;
  readonly head: string;
  readonly names: readonly string[];
  readonly cells: readonly string[];
  readonly values: readonly number[];
  readonly unit: string | null;
  /** By how much each value may miss, as one in millions does by its rounding. */
  readonly miss: number;
  /** What the total rows of the table give in it. */
  readonly totals: readonly number[];
}
const LEAST = 3;
const MOST = 200;

const only = (cell: string): FigureIn | null => {
  const all = figuresIn(cell);
  return all.length === 1 && !/\p{L}{3}/u.test(cell) ? (all[0] ?? null) : null;
};
function columnOf(id: string, head: string, names: readonly string[], cells: readonly string[], totals: readonly string[], isChart: boolean): Column[] {
  const figures = cells.map(only);
  const units = new Set(figures.map((f) => f?.unit ?? null));
  if (cells.length < LEAST || cells.length > MOST || figures.includes(null) || units.size > 1 || cells.some((c) => /^\s*[-−(]/u.test(c))) return [];
  return [{ id, isChart, head: head.replace(/\s*¶\s*/gu, " ").trim(), names: names.map((n) => n.trim()), cells: cells.map((c) => c.trim()), values: figures.map((f) => Number(f?.n ?? 0)), unit: figures[0]?.unit ?? null, miss: Math.min(...figures.map((f) => (f === null ? 0 : halfOf(f)))), totals: totals.flatMap((c) => ((f) => (f === null ? [] : [Number(f.n)]))(only(c))) }];
}

/** The columns of figures of each table, up to its total and less the new rows that no total adds, and the series of each chart. */
function columnsIn(places: readonly Place[], rows: readonly Place[], had?: ReadonlySet<string>): Column[] {
  const tables = Map.groupBy(rows.filter((p) => p.cells !== undefined && p.table !== undefined && p.drawn === undefined), (p) => p.table ?? "");
  const own = [...tables].flatMap(([table, [head, ...rest]]) => {
    const isTotal = (p: Place): boolean => (p.cells ?? []).some((c) => TOTAL.test(c));
    // A subtotal put in over the total that stood ends no column.
    const stood = rest.findIndex((p) => had?.has(p.id) === true && isTotal(p));
    const total = stood < 0 ? rest.findIndex(isTotal) : stood;
    const body = (total < 0 ? rest : rest.slice(0, total)).filter((p) => had?.has(p.id) !== false || !isApart(labelIn(p)));
    return (head?.cells ?? []).flatMap((h, k) => (k === 0 ? [] : columnOf(`${table}|${k}`, h, body.map((p) => p.cells?.[0] ?? ""), body.map((p) => p.cells?.[k] ?? ""), rest.filter(isTotal).map((p) => p.cells?.[k] ?? ""), false)));
  });
  const charts = places.flatMap((p) => (p.drawn === undefined ? [] : columnOf(p.id, p.cells?.[0] ?? "", p.drawn, (p.cells ?? []).slice(1), [], true)));
  return [...own, ...charts];
}

const sum = (c: Column): number => c.values.reduce((n, v) => n + v, 0);
/** What the rows come to before a discount or a grant that one of them takes off, without a minus, as the total under them shows; else their sum. */
function beforeOff(c: Column): number {
  const off = c.values.reduce((n, v, k) => (OFF.test(c.names[k] ?? "") ? n + v : n), 0);
  return c.totals.some((t) => cents(sum(c) - 2 * off) === cents(t)) ? sum(c) - off : sum(c);
}
const stemsOf = (t: string): Set<string> => new Set((t.match(/\p{L}{3,}/gu) ?? []).map((w) => stem(w).slice(0, 4)));
const shares = (a: string, b: string): boolean => {
  const own = stemsOf(a);
  return [...stemsOf(b)].some((w) => own.has(w));
};
const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&").replace(/\s+/gu, "\\s+");
const nameAt = (sentence: string, name: string): number => (/\p{L}{3}/u.test(name) ? sentence.search(new RegExp(`(?<![\\p{L}\\p{N}])${escaped(name)}s?(?![\\p{L}\\p{N}])`, "iu")) : -1);
const like = (n: number, form: string): string => digitsLike(String(cents(n) / 100), form, ",");
const inWords = (c: Column): string => `${c.isChart ? "the values" : "the rows"} ${c.head === "" ? `of ${c.isChart ? "a chart" : "a table"}` : `${c.isChart ? "of" : "under"} "${c.head}"`}`;

/** One column before and after the save, its figures others now. */
type Pair = readonly [was: Column, is: Column];

/** Whether a table without a total was cut to some of its rows, as to the first three: the words tell of them all yet. */
const isCut = ([was, is]: Pair): boolean => is.totals.length === 0 && isCutDown(was.cells.length, is.cells.length) && is.names.every((name, i) => was.names.some((n, j) => n === name && was.cells[j] === is.cells[i]));

/** A total that no row gives; `isEntry`: the words are a cell among others of its row, "177 Quay Lane", which has to say that it is one. */
function totalIn(sentence: string, f: FigureIn, pairs: readonly Pair[], news: readonly Column[], isEntry: boolean): string | null {
  const n = Number(f.n);
  if (f.unit === "%" || news.some((c) => [sum(c), beforeOff(c), ...c.values, ...c.totals].some((x) => cents(x) === cents(n))) || pairs.some(([c]) => c.values.includes(n))) return null;
  const hits = pairs.filter(([was]) => cents(sum(was)) === cents(n) && (f.unit === null || was.unit === null || f.unit === was.unit) && ((digitsIn(n) >= 3 && !isEntry) || WHOLE.test(sentence) || shares(f.of.join(" "), was.head) || shares(sentence, was.head)));
  const [hit] = hits;
  if (hit === undefined || isCut(hit) || worthOf(f).n < 10 || Math.abs(sum(hit[1]) - n) < halfOf(f) + hit[1].miss * hit[1].values.length || new Set(hits.map(([, is]) => cents(sum(is)))).size > 1) return null;
  const now = like(sum(hit[1]), f.text);
  return figuresIn(sentence).some((x) => cents(Number(x.n)) === cents(sum(hit[1]))) ? null : `was what ${inWords(hit[0])} came to, and they come to ${now} now`;
}

const MEAN = /(?<!\p{L})(?:on average|an? average|averages?|the mean|im Schnitt|im Durchschnitt|durchschnittlich|en moyenne)(?!\p{L})/iu;
/** The average of a column's rows, to as many places as it is given. */
function averageIn(sentence: string, f: FigureIn, pairs: readonly Pair[], news: readonly Column[]): string | null {
  if (f.unit === "%" || !MEAN.test(sentence)) return null;
  const places = f.n.split(".")[1]?.length ?? 0;
  const mean = (c: Column): string => (sum(c) / c.values.length).toFixed(places);
  const fits = (c: Column): boolean => Number(mean(c)) === Number(f.n);
  const hits = pairs.filter(([was]) => fits(was) && new Set(was.values).size > 1 && (f.unit === null || was.unit === null || f.unit === was.unit) && (digitsIn(Number(f.n)) >= 3 || (f.unit !== null && f.unit === was.unit) || shares(sentence, was.head)));
  const [hit] = hits;
  if (hit === undefined || news.some(fits) || Math.abs(sum(hit[1]) / hit[1].values.length - Number(f.n)) < halfOf(f) + hit[1].miss || new Set(hits.map(([, is]) => mean(is))).size > 1) return null;
  const now = digitsLike(mean(hit[1]), f.text, ",");
  return figuresIn(sentence).some((x) => Number(x.n) === Number(mean(hit[1]))) ? null : `was the average of ${inWords(hit[0])}, and that is ${now} now`;
}

/** Right before a figure, what makes it the least or the most of a list: "from £12", "up to 12", "between £12 and £40". */
const LEAST_AT = /(?<!\p{L})(?:from|start(?:s|ing)? at|as little as|as few as|between|ab|à partir de|desde)(?: (?:just|only))? ?$/iu;
const MOST_AT = /(?<!\p{L})(?:up to|as much as|as many as|bis zu|jusqu['’]à|hasta)(?: (?:just|only))? ?$/iu;
/** "The largest boat seats 12", "the cheapest is £12 a day": one that is the largest by another measure is no such. */
const [LARGEST, SMALLEST] = [/(?<!\p{L})the (?:largest|biggest|highest)(?!\p{L})/iu, /(?<!\p{L})the (?:smallest|lowest)(?!\p{L})/iu];
const [DEAREST, CHEAPEST] = [/(?<!\p{L})the (?:dearest|most expensive|costliest)(?!\p{L})/iu, /(?<!\p{L})the (?:cheapest|least expensive)(?!\p{L})/iu];
const MONEY = /^(?:[A-Z]{3}|\p{Sc})$/u;
/** From the figure before this one to it, as two ends are written: "£12 to £40", "£12–£40", "£12 and £40". */
const UP_TO = /^\s*(?:to|and|bis|und|à|et|y|[-–—])\s*\p{Sc}?$/iu;
const WENT = /(?<!\p{L})(?:went|gone|moved?|chang\p{L}*|rais\p{L}*|now)(?!\p{L})/iu;

type End = (c: Column) => number;
const least: End = (c) => Math.min(...c.values);
const most: End = (c) => Math.max(...c.values);
/** The least or the most of a column's rows, called so. */
function endIn(sentence: string, f: FigureIn, pairs: readonly Pair[], news: readonly Column[]): string | null {
  if (f.unit === "%" || CHANGE.test(sentence.replace(/(?<!\p{L})up to(?!\p{L})/giu, "")) || WENT.test(sentence)) return null;
  const all = figuresIn(sentence);
  const k = all.findIndex((x) => x.at === f.at);
  const [last, next] = [all[k - 1], all[k + 1]];
  const upTo = (a: FigureIn | undefined, b: FigureIn | undefined): boolean => a !== undefined && b !== undefined && (a.unit === b.unit || b.unit === null) && UP_TO.test(sentence.slice(a.at + a.text.length, b.at));
  const before = sentence.slice(0, f.at);
  const unit = f.unit ?? (last !== undefined && upTo(last, f) ? last.unit : null);
  const isMoney = unit !== null && MONEY.test(unit);
  const alone = (words: RegExp): boolean => words.test(before) && all.length === 1 && !pairs.some(([was]) => was.names.some((name) => nameAt(sentence, name) >= 0));
  const isOne = (of: End) => (c: Column): boolean => of(c) === Number(f.n);
  /** Two ends hold as such only where both were. */
  const areBoth = (a: FigureIn, b: FigureIn) => (c: Column): boolean => least(c) === Number(a.n) && most(c) === Number(b.n);
  const ways: readonly (readonly [isSaid: boolean, of: End, fits: (c: Column) => boolean])[] = [
    [LEAST_AT.test(before) && !upTo(f, next), least, isOne(least)],
    [MOST_AT.test(before) || alone(LARGEST) || (isMoney && alone(DEAREST)), most, isOne(most)],
    [alone(SMALLEST) || (isMoney && alone(CHEAPEST)), least, isOne(least)],
    ...(next !== undefined && upTo(f, next) ? [[true, least, areBoth(f, next)] as const] : []),
    ...(last !== undefined && upTo(last, f) ? [[true, most, areBoth(last, f)] as const] : []),
  ];
  const [, of, fits] = ways.find(([isSaid]) => isSaid) ?? [];
  if (of === undefined || fits === undefined) return null;
  const hits = pairs.filter(([was]) => fits(was) && new Set(was.values).size > 1 && unit === was.unit && (isMoney || shares(sentence, was.head)));
  const [hit] = hits;
  if (hit === undefined || news.some((c) => c.unit === unit && of(c) === Number(f.n)) || Math.abs(of(hit[1]) - Number(f.n)) < halfOf(f) + hit[1].miss || new Set(hits.map(([, is]) => of(is))).size > 1) return null;
  // With its row's name the reader sees whether the words mean it at all: "£3, for "Life vest"" is no boat.
  const whose = hit[1].names[hit[1].values.indexOf(of(hit[1]))] ?? "";
  return `was the ${of === least ? "least" : "most"} of ${inWords(hit[0])}, and that is ${like(of(hit[1]), f.text)} now${whose === "" ? "" : `, for "${whose}"`}`;
}

const TIMES: readonly (readonly [words: RegExp, by: number])[] = [
  [/(?<!\p{L})(?:twice|double|two times)(?= (?:as|the|what|that)(?!\p{L}))/iu, 2],
  [/(?<!\p{L})(?:three times|treble|triple)(?= (?:as|the|what|that)(?!\p{L}))/iu, 3],
  [/(?<!\p{L})half(?= (?:as|the|what|of)(?!\p{L}))/iu, 0.5],
];
const MORE = /(?<!\p{L})(?:more|higher|larger|bigger|greater|dearer|better|longer|older|heavier)(?=(?: \p{L}+){0,4} than(?!\p{L}))/iu;
const LESS = /(?<!\p{L})(?:less|lower|smaller|fewer|cheaper|worse|shorter|younger|lighter)(?=(?: \p{L}+){0,4} than(?!\p{L}))/iu;
/** How far a "twice" may be from two, before and now. */
const [NEAR, FAR] = [0.1, 0.25];

type Said = Pick<ToldOf, "kind" | "shows" | "seen">;
/** Two rows that a sentence names, the one so many times the other, or more than it. */
function comparedIn(sentence: string, pairs: readonly Pair[]): Said[] {
  const times = TIMES.flatMap(([words, by]) => (words.test(sentence) ? [{ by, said: words.exec(sentence)?.[0] ?? "" }] : []));
  const [more, less] = [MORE.exec(sentence), LESS.exec(sentence)];
  if (times.length > 1 || (times.length === 0 && (more === null) === (less === null))) return [];
  // "The Gig paid more than the Punt": the one before these words, the other after them.
  const said = times.length > 0 ? sentence.indexOf(times[0]?.said ?? "") : ((more ?? less)?.index ?? 0);
  const found = pairs.flatMap(([was, is]): Said[] => {
    const named = was.names.flatMap((name, k) => (nameAt(sentence, name) < 0 ? [] : [{ name, k, at: nameAt(sentence, name) }])).toSorted((a, b) => a.at - b.at);
    const [a, b] = named;
    const [i, j] = [is.names.indexOf(a?.name ?? ""), is.names.indexOf(b?.name ?? "")];
    if (a === undefined || b === undefined || named.length !== 2 || i < 0 || j < 0 || a.at > said || b.at < said) return [];
    // Of a table with several columns of figures, the one that the words name.
    if (!was.isChart && pairs.filter(([c]) => c.id.split("|")[0] === was.id.split("|")[0]).length > 1 && !shares(sentence, was.head)) return [];
    const [old, own] = [(was.values[a.k] ?? 0) / (was.values[b.k] ?? 0), (is.values[i] ?? 0) / (is.values[j] ?? 0)];
    const values = `"${a.name}" and "${b.name}", ${was.cells[a.k] ?? ""} and ${was.cells[b.k] ?? ""}, which are ${is.cells[i] ?? ""} and ${is.cells[j] ?? ""} now`;
    const by = times.length > 0 ? undefined : figuresIn(sentence).find((f) => /^\s*(?:\p{L}+ )?$/u.test(sentence.slice(f.at + f.text.length, said)) && f.unit === was.unit);
    const [gap, gapNow] = [Math.abs((was.values[a.k] ?? 0) - (was.values[b.k] ?? 0)), Math.abs((is.values[i] ?? 0) - (is.values[j] ?? 0))];
    if (by !== undefined && cents(gap) === cents(Number(by.n)) && Math.abs(gapNow - Number(by.n)) >= halfOf(by) + was.miss + is.miss) return [{ kind: "order", shows: by.text, seen: `was the difference of ${values}: that is ${like(gapNow, by.text)}` }];
    const [time] = times;
    if (time !== undefined) return Math.abs(old / time.by - 1) <= NEAR && Math.abs(own / time.by - 1) >= FAR ? [{ kind: "ratio", shows: time.said, seen: `was said of ${values}` }] : [];
    const isMore = more !== null;
    return (isMore ? old > 1 && own < 1 : old < 1 && own > 1) ? [{ kind: "order", shows: (more ?? less)?.[0] ?? "", seen: `was said of ${values}` }] : [];
  });
  return found.slice(0, 1);
}

const CHANGE = /(?<!\p{L})(?:ris\p{L}*|rose|grow\p{L}*|grew|increas\p{L}*|up|gain\p{L}*|fell|fall\p{L}*|drop\p{L}*|declin\p{L}*|down|cut|reduc\p{L}*|lower|higher)(?!\p{L})/iu;
/** A change in percent that is the one from the first to the last value of a chart, or from the one amount to the other of a line beside it. */
function changeIn(sentence: string, f: FigureIn, spans: readonly Span[]): string | null {
  if (f.unit !== "%" || !CHANGE.test(sentence) || Number(f.n) === 0) return null;
  const digits = f.n.split(".")[1]?.length ?? 0;
  const by = ([a, b]: readonly [FigureIn, FigureIn]): string => String(Number(Math.abs(((Number(b.n) - Number(a.n)) / Number(a.n)) * 100).toFixed(digits)));
  const right = spans.filter((s) => by(s.was) === f.n);
  if (right.length === 0 || spans.some((s) => by(s.now) === f.n) || right.some((s) => by(s.now) === f.n)) return null;
  const [hit] = right;
  const made = ([a, b]: readonly FigureIn[]): number => (a === undefined || b === undefined ? 0 : Math.abs((Number(b.n) - Number(a.n)) / Number(a.n)) * 100);
  if (hit !== undefined && Math.abs(made(hit.now) - Number(f.n)) < missOf(made, hit.now)) return null;
  return hit === undefined || !Number.isFinite(Number(by(hit.now))) ? null : `was the change from ${hit.was[0].text} to ${hit.was[1].text}, and from ${hit.now[0].text} to ${hit.now[1].text} it is ${by(hit.now)}%`;
}
/** From one figure to another, before the save and now. */
interface Span {
  readonly was: readonly [FigureIn, FigureIn];
  readonly now: readonly [FigureIn, FigureIn];
}

/** The part of the file round a place: its slide, or the lines beside it up to a heading. */
const BESIDE = 4;
function partOf(places: readonly Place[], k: number): Place[] {
  const isSlide = places.some((p) => p.slide !== undefined);
  const from = isSlide ? places.findLastIndex((p, i) => i <= k && p.slide !== undefined) : Math.max(0, k - BESIDE);
  const next = isSlide ? places.findIndex((p, i) => i > k && p.slide !== undefined) : k + BESIDE + 1;
  return places.slice(Math.max(0, from), next < 0 ? places.length : next);
}

const pairOf = (text: string): readonly [FigureIn, FigureIn] | null => {
  const all = figuresIn(text).filter((f) => f.unit !== "%");
  const [a, b] = all;
  return a !== undefined && b !== undefined && all.length === 2 && a.unit === b.unit && Number(a.n) !== 0 && (a.unit !== null || digitsIn(Number(a.n)) > 1) ? [a, b] : null;
};
const endsOf = (p: Place): readonly [FigureIn, FigureIn] | null => {
  const values = (p.cells ?? []).slice(1).map(only);
  const [a, b] = [values[0], values.at(-1)];
  return p.drawn === undefined || values.length < 2 || values.includes(null) || a == null || b == null || Number(a.n) === 0 ? null : [a, b];
};

/** The amounts of a list's points, one each, with the line over them. */
interface Points {
  readonly lead: Place;
  readonly ids: readonly string[];
  readonly amounts: readonly FigureIn[];
}
function pointsIn(places: readonly Place[]): Points[] {
  return places.flatMap((p, i): Points[] => {
    const before = places[i - 1];
    if (p.item === undefined || p.cells !== undefined || before === undefined || (before.item !== undefined && before.list === p.list && before.kind !== "head")) return [];
    const end = places.findIndex((q, k) => k > i && (q.item === undefined || q.list !== p.list));
    const items = places.slice(i, end < 0 ? places.length : end);
    const amounts = items.map((q) => figuresIn(q.text).filter((f) => f.unit !== null && f.unit !== "%"));
    if (items.length < 2 || amounts.some((a) => a.length !== 1) || new Set(amounts.map((a) => a[0]?.unit)).size > 1) return [];
    return [{ lead: before, ids: items.map((q) => q.id), amounts: amounts.flat() }];
  });
}
const added = (p: Points): number => p.amounts.reduce((n, f) => n + Number(f.n), 0);

/** An amount in the line over a list whose points made it. */
function pointsApart(before: readonly Place[], after: readonly Place[]): ToldOf[] {
  const news = pointsIn(after);
  return pointsIn(before).flatMap((was): ToldOf[] => {
    const is = news.find((p) => p.lead.id === was.lead.id);
    const [olds, own] = [was.lead, is?.lead].map((p) => figuresIn(p?.text ?? "").filter((f) => f.unit === was.amounts[0]?.unit));
    const k = olds?.findIndex((f) => cents(Number(f.n)) === cents(added(was))) ?? -1;
    const f = own?.[k];
    if (is === undefined || f === undefined || olds?.length !== own?.length || own?.some((x) => cents(Number(x.n)) === cents(added(is))) === true || Math.abs(added(is) - Number(f.n)) < halfOf(f) + is.amounts.reduce((n, x) => n + halfOf(x, is.amounts), 0) || ONCE.test(is.lead.text)) return [];
    const old = olds?.[k]?.text ?? "";
    const makes = like(added(is), f.text);
    return [{ kind: "points", place: is.lead, at: f.at, shows: f.text, seen: f.text === old ? `was what the ${was.ids.length} points under it came to, and they come to ${makes} now` : `was "${old}", and the points under it come to ${makes}` }];
  });
}

export function toldOfRows(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] }): ToldOf[] {
  const [olds, news] = [columnsIn(before, rows.before), columnsIn(after, rows.after, new Set(rows.before.map((p) => p.id)))];
  const own = new Map(news.map((c) => [c.id, c]));
  const pairs = olds.flatMap((was): Pair[] => {
    const is = own.get(was.id);
    return is === undefined || is.head !== was.head || is.cells.join("|") === was.cells.join("|") ? [] : [[was, is]];
  });
  const now = new Map(after.map((p) => [p.id, p]));
  const said = before.flatMap((was, k): ToldOf[] => {
    const place = now.get(was.id);
    if (place === undefined || was.cells !== undefined || was.computed === true || was.kind === "unseen" || !/\d|\p{L} (?:than|as|of|the) /u.test(was.text)) return [];
    const spans = !/%|per ?cent/u.test(was.text) || !CHANGE.test(was.text) ? [] : partOf(before, k).flatMap((p): Span[] => {
      const other = p.id === was.id ? undefined : now.get(p.id);
      const [a, b] = other === undefined ? [null, null] : p.drawn === undefined ? [pairOf(p.text), pairOf(other.text)] : [endsOf(p), endsOf(other)];
      return a == null || b == null || (a[0].n === b[0].n && a[1].n === b[1].n) ? [] : [{ was: a, now: b }];
    });
    const starts = [...place.text.matchAll(/(?<=[^.\s]{3}[.!?])\s+(?=\p{Lu})|\n|^/gu)].map((m) => m.index + m[0].length);
    return starts.flatMap((start): ToldOf[] => {
      const sentence = sentenceAt(place.text.slice(start), 0);
      if (!was.text.includes(sentence) || sentence.trim() === "" || ONCE.test(sentence)) return [];
      const figures = figuresIn(sentence).flatMap((f): ToldOf[] => {
        const total = pairs.length === 0 ? null : (totalIn(sentence, f, pairs, news, was.kind === "row" && was.table !== undefined) ?? averageIn(sentence, f, pairs, news) ?? endIn(sentence, f, pairs, news));
        const change = total === null && spans.length > 0 ? changeIn(sentence, f, spans) : null;
        const seen = total ?? change;
        return seen === null ? [] : [{ kind: total === null ? "change" : "total", place, at: start + f.at, shows: f.text, seen }];
      });
      const compared = pairs.length === 0 ? [] : comparedIn(sentence, pairs).map((c) => ({ ...c, place, at: start + sentence.indexOf(c.shows) }));
      return [...figures, ...compared];
    });
  });
  return [...said, ...pointsApart(before, after)];
}
