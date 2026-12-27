// A sentence that says a figure rose where its figures say that it fell: "fell from £371 to £402", "£927, up from £946",
// and "up £19 on June" beside a table that gives -£19. An update that writes new figures into last month's sentence leaves
// its verb. The first two are wrong by themselves; the last is told only where the words before went the table's way.
import { saysTotal } from "../../core/totals.ts";
import { DAY_NAMES } from "./dates.ts";
import { figuresIn, isShort, stem, tells, worthOf, type FigureIn } from "./figures.ts";
import type { Place } from "./places.ts";

export interface WrongWay {
  readonly place: Place;
  readonly at: number;
  /** The words that are at odds with the figures, and how. */
  readonly shows: string;
  readonly seen: string;
}

const ALONE = String.raw`(?<=(?:^|[,;(–—]|(?<!\p{L})(?:is|are|was|were|went|goes?|gone|now|still)|\d%?m?)\s*)`;
const UP = String.raw`(?:${ALONE}up|(?<!\p{L})(?:rose|risen|ris(?:e|es|ing)|grew|grown|grow(?:s|ing)?|increas(?:es?|ed|ing)|climb(?:s|ed|ing)?|jump(?:s|ed)?|rais(?:es?|ed|ing)|stieg(?:en)?|gestiegen|steigt|wuchs(?:en)?|gewachsen|erhöht\p{L}*))(?!\p{L})`;
const DOWN = String.raw`(?:${ALONE}down|(?<!\p{L})(?:fell|fall(?:s|en|ing)?|drop(?:s|ped|ping)?|decreas(?:es?|ed|ing)|declin(?:es?|ed|ing)|shrank|shrunk|cut(?:s|ting)?|reduc(?:es?|ed|ing|tions?)|lower(?:s|ed|ing)|fiel(?:en)?|gefallen|gesunken|sank(?:en)?|sinkt|gesenkt|reduziert))(?!\p{L})`;
const [IS_UP, IS_DOWN] = [new RegExp(UP, "giu"), new RegExp(DOWN, "giu")];
/** Words that may stand right before a figure. */
const ABOUT = String.raw`(?:(?:about|around|some|nearly|almost|over|under|only|just|roughly|around|a|an|the|rund|etwa|knapp) )?`;
const [FROM, TO] = [new RegExp(String.raw`(?<!\p{L})(?:from|von) ${ABOUT}$`, "iu"), new RegExp(String.raw`(?<!\p{L})(?:to|auf) ${ABOUT}$`, "iu")];

interface Turn {
  readonly word: string;
  readonly at: number;
  readonly by: 1 | -1;
}
/** The one direction that a stretch of words gives, by the last word that does; null where it gives both or none. */
function turnIn(text: string): Turn | null {
  const all = [...[...text.matchAll(IS_UP)].map((m): Turn => ({ word: m[0], at: m.index, by: 1 })), ...[...text.matchAll(IS_DOWN)].map((m): Turn => ({ word: m[0], at: m.index, by: -1 }))].toSorted((a, b) => a.at - b.at);
  return new Set(all.map((t) => t.by)).size === 1 ? (all.at(-1) ?? null) : null;
}

/** How far the word may stand from its figures. */
const NEAR = 48;
const lastClause = (text: string): string => text.slice(-NEAR).replace(/^.*(?:[.;:!?](?=\s)|(?<!\p{L})(?:but|and|while|whereas|though|although|yet)(?!\p{L}))/su, "");
/** What may stand between the word and "from": "rose sharply", "the drop in hires", "rose by £2", "cut the fee". */
const PLAIN = /^(?:\s+(?:\p{L}+ly|again|further|back|once more|by \S+|\S*\d\S*))*(?:\s+(?:in|on|at|for|of|over|since|during|this|last)(?:\s+(?!\p{L}*ed\s|took|brought|made|left|sent|put|led|went|saw)[\p{L}\d’'-]+){1,3})?\s+$/iu;
const TAKES = /^(?:rais|increas|reduc|cut|lower)/iu;
const OBJECT = /^\s+(?:the|its|our|their|his|her|my|your|this|that|each|an?)(?:\s+(?!took|brought|made|left|sent|put|led|went|saw)[\p{L}’'-]+){1,4}\s+$/iu;
/** Where a lower number is the better one. */
const RANKED = /(?<!\p{L})(?:rank\p{L}*|places?|positions?|league|grades?|tiers?|handicap|seed\p{L}*)(?!\p{L})/iu;
/** "1.2 million" without its currency, which is no figure of its own here. */
const BIG = /^\s?(?:k|mn?|bn|thousand|million|billion|mio\.?|mln|mrd\.?|tsd\.?)(?!\p{L})/iu;
const isYear = (f: FigureIn): boolean => f.unit === null && /^(?:1[89]|20)\d\d$/u.test(f.n);
const minus = (text: string, f: FigureIn): boolean => /[-−–(]\s?$/u.test(text.slice(0, f.at));

/** What a bare figure counts, by the word right after it: "weeks" of "2 weeks". */
const counted = (text: string, f: FigureIn): string => {
  const next = /^[ \u00a0-](\p{L}+)/u.exec(text.slice(f.at + f.text.length))?.[1] ?? "";
  return tells(next) ? stem(next).replace(/s$/u, "") : "";
};
/** What a price is for: "day" of "£9 a day". */
const forWhat = (text: string, f: FigureIn): string => /^\s*(?:an?|per|each|\/)\s*(\p{L}+(?: \p{L}+)?)/iu.exec(text.slice(f.at + f.text.length))?.[1]?.toLowerCase() ?? "";

/** "Fell from £371 to £402", "rose to £927 from £946" and "£927, up from £946". */
function atOdds(text: string): { readonly at: number; readonly shows: string; readonly first: string; readonly last: string; readonly isMore: boolean }[] {
  if (RANKED.test(text)) return [];
  const all = figuresIn(text);
  return all.flatMap((a, k) => {
    const b = all[k + 1];
    if (b === undefined || isYear(a) || isYear(b) || minus(text, a) || minus(text, b)) return [];
    const [one, other] = [forWhat(text, a), forWhat(text, b)];
    if (a.over !== null || b.over !== null || [a, b].some((f) => !isShort(f) && BIG.test(text.slice(f.at + f.text.length)))) return [];
    if ((isShort(a) !== isShort(b) && Math.min(worthOf(a).n, worthOf(b).n) < 1000) ) return [];
    const [things, others] = [a, b].map((f) => counted(text, f));
    if (a.unit === null && things !== "" && others !== "" && things !== others) return [];
    if (one !== "" && other !== "" && one !== other && !one.startsWith(`${other} `) && !other.startsWith(`${one} `)) return [];
    const [x, y] = [worthOf(a), worthOf(b)];
    const [before, between] = [text.slice(0, a.at), text.slice(a.at + a.text.length, b.at)];
    if (x.unit !== y.unit || x.n === y.n || /[\d.;:!?]/u.test(between)) return [];
    const isPair = between.length <= NEAR;
    const lead = lastClause(before);
    // "It rose to 240, after it had fallen from 260": the second figure is another turn's.
    const isOther = turnIn(between) !== null && !/^\s*[,(–—-]?\s*(?:up|down)\s/iu.test(between);
    const [from, to] = FROM.test(before) && TO.test(between) ? [a, b] : TO.test(before) && FROM.test(between) && !isOther ? [b, a] : [null, null];
    const near = isPair && from !== null ? turnIn(lead) : null;
    const gap = near === null ? "" : lead.slice(near.at + near.word.length).replace(FROM, " ").replace(TO, " ");
    const turn = near !== null && ((PLAIN.test(gap) && (a.unit !== null || !/^cut/iu.test(near.word))) || (TAKES.test(near.word) && OBJECT.test(gap))) ? near : null;
    if (from !== null && to !== null) {
      const by = Math.sign(worthOf(to).n - worthOf(from).n);
      return turn === null || by === turn.by ? [] : [{ at: before.length - lead.length + turn.at, shows: text.slice(before.length - lead.length + turn.at, b.at + b.text.length), first: from.text, last: to.text, isMore: by > 0 }];
    }
    // "£927, up from £946": what it was stands second, and nothing after it says to where.
    const down = isPair && FROM.test(between) && /^\s*[,(–—-]?\s*/u.test(between) && !/^\s*(?:to|bis|auf)(?!\p{L})/iu.test(text.slice(b.at + b.text.length)) ? /^\s*[,(–—-]?\s*(?:which (?:is|was) |(?:a|an) )?(.*)$/su.exec(between)?.[1] : undefined;
    const beside = down === undefined ? null : turnIn(`, ${down}`);
    if (beside === null || beside.at > 2) return [];
    return Math.sign(x.n - y.n) === beside.by ? [] : [{ at: a.at, shows: text.slice(a.at, b.at + b.text.length), first: b.text, last: a.text, isMore: x.n > y.n }];
  });
}

interface Row {
  readonly table: string;
  readonly label: string;
  readonly heads: readonly string[];
  readonly cells: readonly string[];
}
function rowsIn(places: readonly Place[]): Row[] {
  const tables = Map.groupBy(places.filter((p) => p.cells !== undefined && p.table !== undefined && p.drawn === undefined), (p) => p.table ?? "");
  return [...tables].flatMap(([table, [head, ...rest]]) => rest.map((p) => ({ table, label: (p.cells?.[0] ?? "").trim(), heads: (head?.cells ?? []).map((h) => h.trim()), cells: (p.cells ?? []).map((c) => c.trim()) })));
}
const amountOf = (cell: string): FigureIn | null => {
  const all = figuresIn(cell);
  return all.length === 1 && !/\p{L}{3}/u.test(cell) ? (all[0] ?? null) : null;
};
const signed = (cell: string): number => (/^\s*[-−–(]/u.test(cell) ? -1 : 1) * Number(amountOf(cell)?.n ?? 0);
const same = (a: FigureIn, b: FigureIn | null): boolean => b !== null && a.n === b.n && (a.unit === b.unit || b.unit === null || a.unit === null);
const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&").replace(/\s+/gu, "\\s+");
const names = (text: string, name: string): boolean => /[\p{L}\p{N}]/u.test(name) && new RegExp(`(?<![\\p{L}\\p{N}])${escaped(name)}(?![\\p{L}\\p{N}])`, "iu").test(text);
const isTime = (head: string): boolean => /\p{L}/u.test(head) && (/\d/u.test(head) || (head.match(/\p{L}+/gu) ?? []).some((w) => DAY_NAMES.has(w.toLowerCase())));

/** Words after a figure that say which way it goes: "£49 more than in May". */
const AFTER = /^\s*(?:(up|more|higher|better|above|ahead|over)|(down|less|fewer|lower|worse|below|behind|under))(?!\p{L})/iu;
interface Told {
  readonly row: Row;
  readonly column: number;
  readonly word: string;
  readonly at: number;
  /** Whether the word goes the way of the table: 1 where both rise or both fall. */
  readonly agrees: 1 | -1;
  readonly isStep: boolean;
  readonly figure: FigureIn;
}
/** The rows of a file's tables, and every amount in them, by which most figures of a text are told to be in none. */
interface Tables {
  readonly rows: readonly Row[];
  readonly amounts: ReadonlySet<string>;
}
function tablesIn(places: readonly Place[]): Tables {
  const rows = rowsIn(places);
  return { rows, amounts: new Set(rows.flatMap((r) => r.cells.slice(1).flatMap((c) => amountOf(c)?.n ?? []))) };
}
/** What a sentence says of a row's change, or of its newest figure against the one before, with the word it says it by. */
function toldIn(text: string, { rows, amounts }: Tables): Told[] {
  return figuresIn(text).flatMap((f): Told[] => {
    if (!amounts.has(f.n)) return [];
    const before = text.slice(0, f.at);
    const lead = lastClause(before).replace(/^.*,(?=.*,)/su, "");
    const after = AFTER.exec(text.slice(f.at + f.text.length));
    const turn = /\d/u.test(lead.slice((turnIn(lead)?.at ?? 0))) ? null : turnIn(lead);
    const isTo = TO.test(before);
    const way = turn !== null ? { ...turn, at: before.length - lead.length + turn.at } : after === null ? null : { word: after[1] ?? after[2] ?? "", at: f.at + f.text.length + after[0].length - (after[1] ?? after[2] ?? "").length, by: after[1] === undefined ? (-1 as const) : (1 as const) };
    if (way === null) return [];
    return rows.flatMap((row): Told[] =>
      row.cells.flatMap((cell, column): Told[] => {
        if (column === 0 || !same(f, amountOf(cell))) return [];
        const isNamed = names(text, row.label) || (saysTotal(row.label) && !rows.some((r) => r.table === row.table && !saysTotal(r.label) && names(text, r.label)));
        if (!isNamed) return [];
        const prior = row.cells[column - 1] ?? "";
        const isStep = isTo && turn !== null && column > 1 && isTime(row.heads[column] ?? "") && isTime(row.heads[column - 1] ?? "") && amountOf(prior) !== null;
        const isChange = !isTo && rows.some((r) => r.table === row.table && signed(r.cells[column] ?? "") < 0);
        const goes = isStep ? Math.sign(signed(cell) - signed(prior)) : isChange ? Math.sign(signed(cell)) : 0;
        return goes === 0 ? [] : [{ row, column, word: way.word, at: way.at, agrees: goes === way.by ? 1 : -1, isStep, figure: f }];
      }),
    );
  });
}

const sentencesOf = (text: string): { readonly at: number; readonly text: string }[] => {
  const starts = [...text.matchAll(/(?<=[.!?])\s+(?=\p{Lu})|\n|^/gu)].map((m) => m.index + m[0].length);
  return starts.map((at, k) => ({ at, text: text.slice(at, starts[k + 1]).trimEnd() }));
};

export function wrongWays(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] }): WrongWay[] {
  const had = new Map(before.map((p) => [p.id, p.text]));
  const [olds, news] = [tablesIn(rows.before), tablesIn(rows.after)];
  return after.flatMap((place): WrongWay[] => {
    if (place.cells !== undefined || place.computed === true || !/\d/u.test(place.text)) return [];
    const was = had.get(place.id);
    return sentencesOf(place.text).flatMap(({ at, text }): WrongWay[] => {
      if (was?.includes(text) !== true) {
        const odd = atOdds(text);
        if (odd.length > 0) return odd.map((o) => ({ place, at: at + o.at, shows: o.shows, seen: `${o.last} is ${o.isMore ? "more" : "less"} than ${o.first}` }));
      }
      if (was === undefined) return [];
      // The words before went the table's way, or all against it, as "saved" does.
      const told = toldIn(text, news);
      if (told.length === 0) return [];
      const old = sentencesOf(was).flatMap((s) => toldIn(s.text, olds));
      return told.flatMap((t): WrongWay[] => {
        // The same amount in another row that the sentence names, the other way.
        if (told.some((o) => o.figure.at === t.figure.at && o.agrees !== t.agrees)) return [];
        const like = old.filter((o) => o.row.table === t.row.table && o.isStep === t.isStep && (t.isStep || (o.row.heads[o.column] ?? "").toLowerCase() === (t.row.heads[t.column] ?? "").toLowerCase()));
        if (like.length === 0 || like.some((o) => o.agrees === t.agrees)) return [];
        const [cell, head] = [t.row.cells[t.column] ?? "", t.row.heads[t.column] ?? ""];
        const seen = t.isStep
          ? `it says "${t.word}", and "${t.row.label}" went from ${t.row.cells[t.column - 1] ?? ""} under "${t.row.heads[t.column - 1] ?? ""}" to ${cell} under "${head}" in a table`
          : `it says "${t.word}", and a table gives "${cell}" for "${t.row.label}" under "${head}"`;
        return [{ place, at: at + t.at, shows: t.word, seen }];
      }).slice(0, 1);
    });
  });
}
