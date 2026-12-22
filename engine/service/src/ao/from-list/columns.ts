// A list's column read into cells: numbers, days and times as such where they are plainly that, and all else as the
// words the list writes. A code is no number: 0073 loses its zeros as one, and a long run of digits its last ones.
import { typedPlain } from "../xlsx/text.ts";
import { numberMeant } from "../xlsx/typed-number.ts";
import { dayOf, type Day, type DayOrder } from "./dates.ts";
import { evened, isTwoWays, markOf, numberOf, type ListNumber } from "./numbers.ts";
import type { DecimalMark, ListSettings } from "./settings.ts";

/** A cell of a list: what the file writes, and what the sheet holds of it. */
export interface ListCell {
  readonly raw: string;
  readonly value: string | number | boolean;
  readonly format: string | null;
  /** Its number shows in a form other than the file's: a day by the order a person gave. */
  readonly turned: boolean;
}

/** What a column kept as words, or read in a way a person may want to know of; rows count from 0 in the column. */
export type ColumnNote =
  | { readonly kind: "code"; readonly example: string; readonly why: "zero" | "long" | "phone" }
  | { readonly kind: "days"; readonly n: number; readonly example: string; readonly reads: readonly DayOrder[] }
  | { readonly kind: "not days"; readonly row: number; readonly example: string }
  | { readonly kind: "no day"; readonly rows: readonly number[]; readonly n: number; readonly example: string; readonly early: boolean }
  | { readonly kind: "zone"; readonly n: number; readonly example: string }
  | { readonly kind: "two ways"; readonly n: number; readonly example: string }
  | { readonly kind: "odd"; readonly rows: readonly number[]; readonly n: number }
  | { readonly kind: "cut short"; readonly row: number; readonly example: string };

export interface ColumnRead {
  readonly cells: readonly (ListCell | null)[];
  readonly notes: readonly ColumnNote[];
}

/** ="0073", as some programs write a code so that Excel keeps its zeros; the words are what stands in the quotes. */
const QUOTED = /^="((?:[^"]|"")*)"$/u;
export const wordsOf = (raw: string): string => QUOTED.exec(raw)?.[1]?.replaceAll('""', '"') ?? raw;

export const word = (raw: string): ListCell => {
  const value = wordsOf(raw).replace(/\r\n?/gu, "\n");
  return { raw, value, format: /^[-+]?\d+$/u.test(value.trim()) ? "@" : null, turned: false };
};

const DIGITS = /^\+?\d+$/u;
/** The digits General shows whole; a longer number shows as 1.23E+11. */
const LONG = /^\d{12,}$/u;
const PHONE = /^\+?[\d(][\d ()/.-]*\d$/u;
const isPhone = (v: string): boolean =>
  /^\+\d{8,}$/u.test(v) || (PHONE.test(v) && /[ )-]/u.test(v) && v.replace(/\D/gu, "").length >= 7 && numberMeant(v) === null && !isDay(v) && !/^\d{4}-\d\d-\d\d/u.test(v));
const isDay = (v: string): boolean => dayOf(v, "day") !== null || dayOf(v, "month") !== null;

/** Why the column's digits are codes, by the first value that tells it; null for numbers. */
function codeOf(values: readonly string[]): Extract<ColumnNote, { readonly kind: "code" }> | null {
  // A column with decimals or thousands holds amounts, whatever one value of it looks like.
  if (values.some((v) => /^-?[\d,.]*\d[.,]\d+$/u.test(v))) return null;
  for (const [why, is] of [["zero", (v: string) => /^0\d+$/u.test(v)], ["phone", isPhone], ["long", (v: string) => LONG.test(v)]] as const) {
    const example = values.find(is);
    if (example !== undefined) return { kind: "code", example, why };
  }
  return null;
}

const CLOCK = /^\d{1,2}:\d{2}(?::\d{2})?$/u;
const ISO_SHAPE = /^\d{4}-\d\d-\d\d(?:$|[T ]\d)/u;
const ZONED = /^\d{4}-\d\d-\d\d[T ]\d\d:\d\d(?::\d\d(?:\.\d+)?)?(?:Z|[+-]\d\d:?\d\d)$/u;
const TRUTH = /^(?:true|false)$/iu;
/** A number another program wrote with its last digits already gone. */
const CUT_SHORT = /^\d(?:[.,]\d+)?E\+(?:1[1-9]|[2-9]\d)$/iu;

/** A time of day, or null for a value that is none. */
function timeOf(v: string): ListNumber | null {
  const t = CLOCK.test(v) ? typedPlain(v) : null;
  return t?.kind === "value" && typeof t.value === "object" && t.value !== null && "number" in t.value ? { n: t.value.number, format: t.value.format } : null;
}

/** A day in the one form every reader takes one way: 2026-05-04, with a time or none. */
function isoDay(v: string): Day | null {
  const plain = v.replace(/(:\d\d)\.0+$/u, "$1");
  const t = /^\d{4}-\d\d-\d\d(?:$|[T ])/u.test(plain) ? typedPlain(plain) : null;
  if (t?.kind !== "value" || typeof t.value !== "object" || t.value === null || !("date" in t.value)) return null;
  const day = dayOf(plain.replace("T", " "), "day");
  return day === null ? null : { n: day.n, format: day.format };
}

const held = (raw: string, x: { readonly n: number; readonly format: string | null }, turned = false): ListCell => ({ raw, value: x.n, format: x.format, turned });

const numberCell = (raw: string, x: ListNumber | null): ListCell | null => (x === null ? null : held(raw, x));

/** The days of a column that writes them in another form: all of it turned where a person gave the order and it fits. */
function daysOf(raws: readonly string[], order: DayOrder | null): { readonly cells: readonly (ListCell | null)[] | null; readonly note: ColumnNote | null } {
  const filled = raws.map((r) => r.trim());
  const days = filled.filter((v) => isoDay(v) === null && isDay(v));
  const n = filled.filter((v) => v !== "").length;
  if (days.length === 0 || days.length * 2 < n) return { cells: null, note: null };
  const reads = (["day", "month"] as const).filter((o) => days.every((v) => dayOf(v, o) !== null));
  const note = { kind: "days", n: days.length, example: days[0] ?? "", reads } as const;
  if (order === null) return { cells: null, note };
  const bad = filled.findIndex((v) => v !== "" && dayOf(v, order) === null);
  if (bad >= 0) return { cells: null, note: { kind: "not days", row: bad, example: filled[bad] ?? "" } };
  const read = filled.map((v) => (v === "" ? null : dayOf(v, order)));
  // One form for the column: two digits for every day and month where one is written so.
  const padded = read.find((d) => /^(?:dd|mm)\W/u.test(d?.format ?? ""))?.format;
  return { cells: read.map((d, k) => (d === null ? null : held(raws[k] ?? "", { n: d.n, format: /^[dm]\W/u.test(d.format) ? (padded ?? d.format) : d.format }, true))), note: null };
}

/** The column's values under its header, "" for none. `mark` is the decimal mark the rest of the file tells. */
export function readColumn(raws: readonly string[], mark: DecimalMark | null, settings: ListSettings): ColumnRead {
  const values = raws.map((r) => r.trim());
  const filled = values.filter((v) => v !== "");
  const days = daysOf(raws, settings.order);
  if (days.cells !== null) return { cells: days.cells, notes: [] };
  const all = (is: (v: string) => boolean): boolean => filled.length > 0 && filled.every(is);
  if (all((v) => TRUTH.test(v)))
    return { cells: raws.map((raw, k) => (values[k] === "" ? null : { raw, value: values[k]?.toLowerCase() === "true", format: null, turned: false })), notes: [] };
  const code = codeOf(filled);
  const told = settings.decimal ?? markOf(filled);
  const own = told === "both" ? null : (told ?? mark);
  const clocks = filled.filter((v) => CLOCK.test(v));
  const times = clocks.length * 2 >= filled.length && clocks.every((v) => timeOf(v) !== null);
  const numbers = evened(values.map((v) => (code !== null && DIGITS.test(v) ? null : numberOf(v, own))));
  const bare = numbers.some((x, k) => x !== null && !/^\(.*\)$/u.test(values[k] ?? ""));
  const cells = raws.map((raw, k): ListCell | null => {
    const v = values[k] ?? "";
    if (v === "") return null;
    const day = isoDay(v);
    if (day !== null) return held(raw, day);
    const time = CLOCK.test(v) ? (times ? timeOf(v) : null) : undefined;
    // (4) is a number below nothing beside other numbers, and a mark in words of its own.
    const number = time !== undefined ? time : bare ? (numbers[k] ?? null) : null;
    return numberCell(raw, number) ?? word(raw);
  });
  return { cells, notes: [...(code === null ? [] : [code]), ...(days.note === null ? [] : [days.note]), ...notesOf(values, cells, own)] };
}

function notesOf(values: readonly string[], cells: readonly (ListCell | null)[], mark: DecimalMark | null): ColumnNote[] {
  const zoned = values.filter((v) => ZONED.test(v));
  const twoWays = mark === null ? values.filter((v) => isTwoWays(v) && !isPhone(v)) : [];
  const short = values.findIndex((v) => CUT_SHORT.test(v));
  const numbers = cells.filter((c) => typeof c?.value === "number").length;
  const words = cells.flatMap((c, k) => (typeof c?.value === "string" && !twoWays.includes(values[k] ?? "") ? [k] : []));
  const noDays = words.filter((k) => ISO_SHAPE.test(values[k] ?? "") && !ZONED.test(values[k] ?? ""));
  const noDay = values[noDays[0] ?? -1];
  const odd = words.filter((k) => !noDays.includes(k));
  return [
    ...(zoned.length === 0 ? [] : [{ kind: "zone", n: zoned.length, example: zoned[0] ?? "" } as const]),
    ...(twoWays.length === 0 ? [] : [{ kind: "two ways", n: twoWays.length, example: twoWays[0] ?? "" } as const]),
    ...(noDay === undefined ? [] : [{ kind: "no day", rows: noDays.slice(0, 3), n: noDays.length, example: noDay, early: noDay < "1900" } as const]),
    ...(odd.length > 0 && numbers > odd.length ? [{ kind: "odd", rows: odd.slice(0, 3), n: odd.length } as const] : []),
    ...(short < 0 ? [] : [{ kind: "cut short", row: short, example: values[short] ?? "" } as const]),
  ];
}
