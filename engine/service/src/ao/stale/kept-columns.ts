// What a column of a table held in all its rows before a save, and no longer does: shares that came to 100%, a number
// that no two rows had, rows in the order of their days or counted one by one, an end that is not before its start,
// bounds of which each began where the one before it ended, and names of which none stood twice in a round.
// Certain, since each of them was so in every row; the save may have meant to end it, so each is told to be looked at.
import { bandsUnkept } from "./bands.ts";
import { onceUnkept } from "./once-each.ts";
import { agesUnkept, balanceUnkept, placesUnkept, twinsUnkept } from "./kept-rows.ts";
import { duesUnkept, runsUnkept } from "./kept-runs.ts";
import type { Place } from "./places.ts";
import { momentsIn, orderIn } from "./spans.ts";
import { amount, cents, isApart, labelIn } from "./sums.ts";
import { cellOf, isCutDown, newOf, underSaid, type Table } from "./table-columns.ts";

export interface ColumnOff {
  readonly kind: "shares" | "twice" | "turned" | "order" | "counted" | "bands" | "once" | "balance" | "places" | "ages" | "run" | "due" | "twin";
  /** The row and the column where it shows, and the words there. */
  readonly place: Place;
  readonly column: number;
  readonly shows: string;
  readonly seen: string;
  /** The figures of it, none of them a fault where they were given so. */
  readonly figures?: readonly string[];
}

/** Rows by which no chance made a column so; of rows in the order of their days, more. */
const [ROWS, IN_ORDER] = [3, 4];
/** Rows past which a table is a store of its own. */
const STORE = 2000;

const TOTAL = /^(?:(?:grand |sub)?totals?|sum|all|gesamt|summe|total général)(?!\p{L})/iu;
const isTotal = (p: Place): boolean => (p.cells ?? []).some((c) => TOTAL.test(c.trim()));

/** The rows of the file as it was, by which a new one is known, and those of them that were totals. */
interface Stood {
  readonly ids: ReadonlySet<string>;
  readonly totals: ReadonlySet<string>;
}
const stoodIn = (rows: readonly Place[]): Stood => ({ ids: new Set(rows.map((p) => p.id)), totals: new Set(rows.filter(isTotal).map((p) => p.id)) });

/** The rows of a list, up to its total: what stands under one, last year's or a rest, is no row of it, nor is a new subtotal or "of which …". */
function listed(rows: readonly Place[], stood: Stood | null): Place[] {
  const old = rows.findIndex((p) => stood?.totals.has(p.id) === true);
  const total = old > 0 ? old : rows.findIndex(isTotal);
  const own = total > 0 ? rows.slice(0, total) : rows.filter((p) => !isTotal(p));
  return own.filter((p) => stood === null || stood.ids.has(p.id) || !isApart(labelIn(p)));
}

/** The tables of a file, each with the names over its columns and its rows but those of totals. */
function tablesIn(rows: readonly Place[], stood: Stood | null = null): Table[] {
  const all = Map.groupBy(rows.filter((p) => p.cells !== undefined && p.table !== undefined && p.drawn === undefined), (p) => p.table ?? "");
  return [...all.values()].flatMap(([head, ...body]) => (head === undefined || body.length < 2 || body.length > STORE ? [] : [{ heads: (head.cells ?? []).map((c) => c.trim()), body: listed(body, stood) }]));
}

const PERCENT = /^(\d{1,3}(?:[.,]\d+)?)[ \u00a0]?%$/u;
const SHARE = /(?<!\p{L})(?:shares?|split|proportion|portion|anteile?|part)(?!\p{L})/iu;
const WHOLE = 100;
/** The shares of a column, in hundredths of a percent, null where a cell is none. */
const sharesIn = (body: readonly Place[], k: number): (number | null)[] => body.map((p) => (p.formulas?.has(k) === true && !PERCENT.test(cellOf(p, k)) ? null : ((m) => (m === null ? null : Math.round(Number((m[1] ?? "").replace(",", ".")) * WHOLE)))(PERCENT.exec(cellOf(p, k)))));
const sumOf = (all: readonly (number | null)[]): number => all.reduce((n: number, x) => n + (x ?? 0), 0);

function sharesUnkept(was: Table, now: Table, k: number): ColumnOff[] {
  const [old, is] = [sharesIn(was.body, k), sharesIn(now.body, k)];
  if (old.length < ROWS || is.length < 2 || [...old, ...is].includes(null) || sumOf(old) !== WHOLE * WHOLE) return [];
  // Four boats that each pay 25% down are no whole.
  if (new Set(old).size === 1 && !SHARE.test(was.heads[k] ?? "")) return [];
  const had = new Map(was.body.map((p) => [p.id, cellOf(p, k)]));
  // The three largest shares, kept alone, are still shares of the same whole.
  if (isCutDown(was.body.length, now.body.length) && now.body.every((p) => had.get(p.id) === cellOf(p, k))) return [];
  const changed = now.body.filter((p) => had.get(p.id) !== cellOf(p, k)).length + was.body.filter((p) => !now.body.some((q) => q.id === p.id)).length;
  // Shares that a program worked out anew and rounded may be off by half a step each.
  const step = is.every((n) => (n ?? 0) % WHOLE === 0) ? WHOLE : is.every((n) => (n ?? 0) % 10 === 0) ? 10 : 1;
  const off = sumOf(is) - WHOLE * WHOLE;
  const at = now.body.find((p) => had.get(p.id) !== cellOf(p, k)) ?? now.body[0];
  if (at === undefined || Math.abs(off) <= (step * changed) / 2) return [];
  const shows = cellOf(at, k);
  return [{ kind: "shares", place: at, column: k, shows, seen: `the shares ${underSaid(now, k)} came to 100% and come to ${Number((sumOf(is) / WHOLE).toFixed(2))}% now`, figures: now.body.map((p) => cellOf(p, k)) }];
}

const NUMBERED = /^(?:(?:\p{L}+\.? )?(?:no|nr|num|number|nummer|ref|reference|id|code)\.?|#|n[°º]|№)$/iu;
const BARE = /^(\d{1,4})[.)]?$/u;
const CODE = /^(?=\S*\d)[\p{Lu}\d]{1,8}(?:[-–/.][\p{Lu}\d]{1,8}){0,3}$/u;
const isFirst = (t: Table, k: number): boolean => t.body.every((p) => (p.cells ?? []).slice(0, k).every((c) => c.trim() === ""));

/** Rows counted 1, 2, 3 of which a new one leaves a number out. */
function countUnkept(was: Table, now: Table, k: number): ColumnOff[] {
  const number = (p: Place): number => Number(BARE.exec(cellOf(p, k))?.[1] ?? Number.NaN);
  const [old, is] = [was.body.map(number), now.body.map(number)];
  const inTurn = (ns: readonly number[], at: number): boolean => at === 0 || ns[at] === (ns[at - 1] ?? 0) + 1;
  if (now.heads.length < 2 || !isFirst(was, k) || old.length < ROWS || old[0] !== 1 || !old.every((_, i) => inTurn(old, i)) || is.some(Number.isNaN) || now.body.length <= was.body.length) return [];
  const at = is.findIndex((_, i) => !inTurn(is, i));
  const place = now.body[at];
  return place === undefined ? [] : [{ kind: "counted", place, column: k, shows: cellOf(place, k), seen: `the rows ${underSaid(now, k)} were counted one by one, and "${cellOf(place, k)}" stands after "${cellOf(now.body[at - 1] ?? place, k)}" now` }];
}

/** Whether rows of one number share what its one row had, as a bill that two budgets pay, or one of them takes off from it, as a credit note. */
const areShared = (was: Table, code: string, k: number, rows: readonly Place[]): boolean =>
  was.heads.some((_, c) => {
    const [had, parts] = [was.body.find((p) => cellOf(p, k) === code), rows.map((p) => amount(cellOf(p, c)))];
    const whole = had === undefined ? null : amount(cellOf(had, c));
    return c !== k && whole !== null && !parts.includes(null) && (parts.some((n) => (n ?? 0) < 0) || cents(parts.reduce((n: number, x) => n + (x ?? 0), 0)) === cents(whole));
  });

/** A number of one row each that two rows have. */
function twiceUnkept(was: Table, now: Table, k: number): ColumnOff[] {
  const old = was.body.map((p) => cellOf(p, k));
  const isCode = (c: string): boolean => CODE.test(c) && c.length > 1;
  if (old.length < ROWS || new Set(old).size !== old.length || !old.every(isCode)) return [];
  const isNumbered = NUMBERED.test(was.heads[k] ?? "");
  if (!isNumbered && !(isFirst(was, k) && old.every((c, i) => /\p{L}/u.test(c) && (i === 0 || c > (old[i - 1] ?? ""))))) return [];
  const fresh = newOf(was, now, k);
  const twins = [...Map.groupBy(now.body.filter((p) => isCode(cellOf(p, k))), (p) => cellOf(p, k)).entries()].filter(([, ps]) => ps.length > 1 && ps.some((p) => fresh.has(p)) && new Set(ps.map((p) => p.text)).size === ps.length && !areShared(was, cellOf(ps[0] as Place, k), k, ps));
  return twins.slice(0, 1).flatMap(([code, ps]): ColumnOff[] => {
    const place = ps.findLast((p) => fresh.has(p));
    const more = twins.length - 1;
    return place === undefined ? [] : [{ kind: "twice", place, column: k, shows: code, seen: `"${code}" stands ${ps.length === 2 ? "twice" : `${ps.length} times`} ${underSaid(now, k)}${more > 0 ? `, and so ${more === 1 ? "does one more" : `do ${more} more`}` : ""}, where each row had a number of its own` }];
  });
}

/** A day in each cell of a column: the one it gives, null where it gives none or two, or its words leave the year out. */
function daysIn(t: Table, k: number): (number | null)[] {
  const order = orderIn(t.body.map((p) => cellOf(p, k)));
  return t.body.map((p) => {
    const [one, two] = momentsIn(cellOf(p, k), undefined, order);
    return one === undefined || two !== undefined || !one.hasYear ? null : one.n;
  });
}
const ONLY_DAY = /^(?:\p{L}{2,10}\.?,? )?(?:\d{1,2}(?:st|nd|rd|th|\.)? \p{L}{3,9}\.?,? \d{4}|\p{L}{3,9}\.? \d{1,2}(?:st|nd|rd|th)?,? \d{4}|\d{4}-\d\d-\d\d|\d{1,2}[/.]\d{1,2}[/.]\d{2,4})$/u;

const FROM = /^(?:from|starts?|started|start date|start day|begins?|begin(?:ning)?|first day|opens?|arriv\p{L}*|check.?in|von|ab|beginn|du|début)$/iu;
const TO = /^(?:to|until|till|ends?|ended|end date|end day|finish\p{L}*|last day|clos\p{L}*|depart\p{L}*|leaves?|check.?out|returns?|bis|ende|au|fin)$/iu;
/** A row whose end stands before its start, where none did. */
function turnedIn(was: Table, now: Table): ColumnOff[] {
  const [a, b] = [now.heads.findIndex((h) => FROM.test(h)), now.heads.findIndex((h) => TO.test(h))];
  if (a < 0 || b < 0 || was.heads[a] !== now.heads[a] || was.heads[b] !== now.heads[b]) return [];
  const turned = (t: Table): Place[] => {
    const [from, to] = [daysIn(t, a), daysIn(t, b)];
    return t.body.filter((_, i) => from[i] != null && to[i] != null && (from[i] ?? 0) > (to[i] ?? 0));
  };
  if (turned(was).length > 0) return [];
  return turned(now).slice(0, 2).map((place) => ({ kind: "turned", place, column: a, shows: cellOf(place, a), seen: `"${cellOf(place, a)}" under "${now.heads[a] ?? ""}" is after "${cellOf(place, b)}" under "${now.heads[b] ?? ""}"`, figures: [] }));
}

/** Whether a column counts the rows 1, 2, 3: a new one at the end has its place by its number. */
const isCounted = (t: Table): boolean => t.heads.some((_, k) => t.body.every((p, i) => Number(BARE.exec(cellOf(p, k))?.[1]) === i + 1));
/** A new row, or one whose day was changed, that stands out of the order of the days. */
function orderUnkept(was: Table, now: Table): ColumnOff[] {
  for (let k = 0; k < was.heads.length; k++) {
    const old = daysIn(was, k);
    if (old.length < IN_ORDER || !was.body.every((p) => ONLY_DAY.test(cellOf(p, k))) || new Set(old).size < IN_ORDER) continue;
    const way = [1, -1].find((w) => old.every((n, i) => i === 0 || ((n ?? 0) - (old[i - 1] ?? 0)) * w >= 0));
    if (way === undefined) continue;
    const [is, fresh] = [daysIn(now, k), newOf(was, now, k)];
    if (is.includes(null)) return [];
    const kept = is.filter((_, i) => !fresh.has(now.body[i] as Place));
    if (fresh.size > 2 || !kept.every((n, i) => i === 0 || ((n ?? 0) - (kept[i - 1] ?? 0)) * way >= 0)) return [];
    const at = is.findIndex((n, i) => fresh.has(now.body[i] as Place) && ((i > 0 && ((n ?? 0) - (is[i - 1] ?? 0)) * way < 0) || (i < is.length - 1 && ((is[i + 1] ?? 0) - (n ?? 0)) * way < 0)));
    const [place, before, after] = [now.body[at], now.body[at - 1], now.body[at + 1]];
    if (place === undefined || (isCounted(now) && !was.body.some((p) => p.id === place.id))) return [];
    const isLate = before !== undefined && ((is[at] ?? 0) - (is[at - 1] ?? 0)) * way < 0;
    return [{ kind: "order", place, column: k, shows: cellOf(place, k), seen: `the rows stood in the order of their days ${underSaid(now, k)}, and "${cellOf(place, k)}" stands ${isLate ? "after" : "before"} "${cellOf((isLate ? before : after) ?? place, k)}" now` }];
  }
  return [];
}

/** By what a chart's values are shares, which it may hold as 0.4 or as 40; null for any other values. */
function scaleOf(p: Place): number | null {
  const values = (p.cells ?? []).slice(1);
  if (values.every((v) => PERCENT.test(v.trim()))) return 0;
  const sum = Math.round(values.reduce((n, v) => n + Number(v.trim() === "" ? Number.NaN : v), 0) * 1e6) / 1e6;
  return sum === 1 ? WHOLE : sum === WHOLE && /%|(?<!\p{L})(?:shares?|per ?cent)(?!\p{L})/iu.test(p.cells?.[0] ?? "") ? 1 : null;
}
/** A chart's series as a table of its categories and their shares. */
const drawnAs = (p: Place, scale: number): Table => ({
  heads: ["", (p.cells?.[0] ?? "").trim()],
  body: (p.drawn ?? []).map((name, k) => {
    const value = (p.cells?.[k + 1] ?? "").trim();
    return { ...p, id: name, cells: [name, scale === 0 ? value : `${Number((Number(value) * scale).toFixed(2))}%`] };
  }),
});
function chartsOff(before: readonly Place[], after: readonly Place[]): ColumnOff[] {
  const now = new Map(after.map((p) => [p.id, p]));
  return before.flatMap((p): ColumnOff[] => {
    const place = now.get(p.id);
    const scale = p.drawn === undefined ? null : scaleOf(p);
    if (scale === null || place?.drawn === undefined || place.text === p.text) return [];
    return sharesUnkept(drawnAs(p, scale), drawnAs(place, scale), 1).map((s) => ({ ...s, place, column: 0, seen: s.seen.replace(/^the shares \S+ .*? came to/u, "the shares that the chart draws came to") }));
  });
}

export function columnsOff(before: readonly Place[], after: readonly Place[]): ColumnOff[] {
  const olds = tablesIn(before);
  return [...chartsOff(before, after), ...(olds.length === 0 ? [] : tablesOff(olds, tablesIn(after, stoodIn(before))))];
}
/** Whether a table is another written anew in some of its columns, so that no row is known by its words: as many rows, one column the same in all of them. */
const isLike = (was: Table, now: Table): boolean =>
  was.heads.length === now.heads.length && was.body.length === now.body.length && now.heads.some((_, k) => now.body.every((p, n) => ((old) => old !== undefined && cellOf(p, k) !== "" && cellOf(old, k) === cellOf(p, k))(was.body[n])));
function tablesOff(olds: readonly Table[], news: readonly Table[]): ColumnOff[] {
  return news.flatMap((now): ColumnOff[] => {
    const ids = new Set(now.body.map((p) => p.id));
    const was = olds.find((t) => t.body.filter((p) => ids.has(p.id)).length * 2 > Math.min(t.body.length, now.body.length));
    if (was === undefined) return olds.filter((t) => isLike(t, now)).slice(0, 1).flatMap((t) => twinsUnkept(t, now));
    if (was.heads.length !== now.heads.length || was.body.map((p) => p.text).join("\n") === now.body.map((p) => p.text).join("\n")) return [];
    const columns = now.heads.flatMap((_, k): ColumnOff[] => {
      const counted = countUnkept(was, now, k);
      return [...sharesUnkept(was, now, k), ...(counted.length > 0 ? counted : twiceUnkept(was, now, k))];
    });
    const turned = turnedIn(was, now);
    return [...columns, ...turned, ...(turned.length > 0 ? [] : orderUnkept(was, now)), ...bandsUnkept(was, now), ...onceUnkept(was, now), ...balanceUnkept(was, now), ...placesUnkept(was, now), ...agesUnkept(was, now), ...runsUnkept(was, now), ...duesUnkept(was, now), ...twinsUnkept(was, now)];
  });
}
