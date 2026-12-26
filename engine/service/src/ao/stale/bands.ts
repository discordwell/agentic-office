// The bounds of a table's rows, "50 to 64", "65 to 79", that no longer follow one another since a save changed one of
// them: numbers that no row has, or that two have. Certain, since each row began where the one before it ended.
import type { ColumnOff } from "./kept-columns.ts";
import type { Place } from "./places.ts";
import { cellOf, newOf, underSaid, type Table } from "./table-columns.ts";

interface Band {
  readonly place: Place;
  readonly from: number;
  readonly to: number;
}
const NUMBER = String.raw`[£$€]?\s?(\d[\d,]*(?:\.\d+)?)\s?(?:\p{L}{1,3}|%)?`;
const BAND = new RegExp(String.raw`^${NUMBER}\s?(?:–|—|-|to|bis|à|a|al|tot|til|till)\s?${NUMBER}(?:\s\p{L}+)?$`, "iu");
/** Rows with bounds from which on they follow one another by no chance. */
const FEW = 3;
/** "10.25", a time or a day: what a programme or a plan says of those is followed elsewhere. */
const MOMENT = /^\d{1,2}[.:][0-5]\d$/u;
const numberIn = (s: string | undefined): number => Number((s ?? "").replaceAll(",", ""));

/** The columns that give the bounds: one that has both, or a lower and an upper beside it. */
type Of = readonly [number] | readonly [number, number];
const [LOWER, UPPER] = [/^(?:from|min|minimum|over|lower|start|von|ab|de|desde|van)(?!\p{L})/iu, /^(?:to|up to|max|maximum|under|upper|end|bis|à|hasta|tot)(?!\p{L})/iu];
const ofHeads = (heads: readonly string[]): Of[] => heads.map((h, k): Of => (LOWER.test(h) && UPPER.test(heads[k + 1] ?? "") ? [k, k + 1] : [k]));
const boundsOf = (p: Place, [k, to]: Of): string => (to === undefined ? cellOf(p, k) : `${cellOf(p, k)} to ${cellOf(p, to)}`);

/** The rows that give two bounds, by the lower; null where one says anything but bounds or an open end. */
function bandsIn(t: Table, of: Of): Band[] | null {
  const all = t.body.map((place) => ({ place, cell: boundsOf(place, of), m: BAND.exec(boundsOf(place, of)) }));
  // "Under 50" and "85 and over" are the ends of the scale.
  if (all.some(({ m, cell }) => m === null && !/^(?=.*\d)(?=.*[\p{L}<>≤≥+]).{1,24}$/u.test(cell)) || t.body.some((p) => of.some((k) => p.formulas?.has(k) === true))) return null;
  if (all.every(({ m }) => m === null || [m[1], m[2]].every((n) => MOMENT.test(n ?? "")))) return null;
  const bands = all.flatMap(({ place, m }) => (m === null ? [] : [{ place, from: numberIn(m[1]), to: numberIn(m[2]) }]));
  return bands.length < FEW || bands.some((b) => b.from > b.to) ? null : bands.toSorted((a, b) => a.from - b.from);
}
/** How far each band begins from the end of the one before it, where all are as far: 0, 1 or a hundredth. */
function stepOf(bands: readonly Band[]): number | null {
  const steps = bands.slice(1).map((b, i) => Math.round((b.from - (bands[i]?.to ?? 0)) * 1000) / 1000);
  const [step = -1] = steps;
  return step >= 0 && step <= 1 && steps.every((s) => s === step) ? step : null;
}

export function bandsUnkept(was: Table, now: Table): ColumnOff[] {
  return ofHeads(now.heads).flatMap((of): ColumnOff[] => {
    const [k] = of;
    const [old, is] = [bandsIn(was, of), bandsIn(now, of)];
    const step = old === null ? null : stepOf(old);
    if (is === null || step === null || stepOf(is) === step) return [];
    const at = is.findIndex((b, i) => i > 0 && Math.abs(b.from - (is[i - 1]?.to ?? 0) - step) > 1e-6);
    const [below, above] = [is[at - 1], is[at]];
    if (below === undefined || above === undefined) return [];
    const fresh = new Set(of.flatMap((c) => [...newOf(was, now, c)]));
    const place = fresh.has(above.place) || !fresh.has(below.place) ? above.place : below.place;
    const [low, high] = above.from > below.to ? [below.to + step, above.from - step] : [above.from, Math.min(above.to, below.to)];
    const span = low >= high ? String(Number(low.toFixed(2))) : `${Number(low.toFixed(2))} to ${Number(high.toFixed(2))}`;
    const what = above.from > below.to ? `${span} ${low >= high ? "is" : "are"} in none of them` : `${span} ${low >= high ? "is" : "are"} in two of them`;
    return [{ kind: "bands", place, column: k, shows: cellOf(place, k), seen: `each row ${underSaid(now, k)} began where the one before it ended, and "${boundsOf(above.place, of)}" comes after "${boundsOf(below.place, of)}" now: ${what}`, figures: [...fresh].flatMap((p) => of.map((c) => cellOf(p, c))) }];
  });
}
