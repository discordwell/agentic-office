// The times of a programme that no longer fit each other once a save changed some of them: a part that runs from 10.10
// to 10.40 and is said to take 45 minutes, one that begins before the one above it ends, or a stretch of time that no
// part has. Certain, since in the table or list as it was each length was right and each part began as the one before
// it ended.
import { rowsOf } from "./sums.ts";
import type { Place } from "./places.ts";

/** A part of a programme: when it begins and ends, in minutes, with the words that say so, and how long it is said to take. */
interface Part {
  readonly place: Place;
  readonly from: number;
  readonly begins: string;
  readonly to: number | null;
  readonly ends: string;
  readonly long: number | null;
  readonly lasts: string;
  readonly name: string;
}

/** Which cells say it. `end`: null where no cell does, and the same as `begin` for "10.10–10.40"; `per`: the minutes in one of a length's bare numbers. */
interface Form {
  readonly begin: number;
  readonly end: number | null;
  readonly long: number | null;
  readonly per: number;
  /** Which cell names the part, where one does. */
  readonly name: number | null;
}

export interface Untimed {
  /** What is wrong: a length that is not the one its times have, two parts at once, or time that is no part's. */
  readonly kind: "long" | "over" | "free";
  /** Whether its parts begin on days and not at times. */
  readonly isDays: boolean;
  readonly column: number;
  readonly parts: readonly { readonly place: Place; readonly name: string; readonly begins: string; readonly ends: string; readonly lasts: string; readonly before: string; readonly until: string }[];
}

/** Parts whose lengths are right, or that begin as the one before ends, by which no chance made them so. */
const [LENGTHS, JOINTS] = [2, 3];
const [HOUR, HALF_DAY] = [60, 720];

const CLOCK = String.raw`(?:[01]?\d|2[0-4])(?:[.:h]| h )[0-5]\d(?::00)?(?!\d|[.:]\d)(?: ?[ap]\.?m\b\.?| ?uhr\b)?|(?:1[0-2]|[1-9]) ?[ap]\.?m\b\.?`;
const TIME = new RegExp(`^(?:${CLOCK})`, "iu");
const BARE = /^\d{1,3}(?:[.,]\d{1,2})?$/u;
const TO = /^\s*(?:[–—-]|to|until|till|bis|à|til|tot)\s*/iu;
const MINUTES = String.raw`(?:m|mins?|minutes?|minuten)(?!\p{L})\.?`;
const LONG = new RegExp(String.raw`(?<![\d.,])(?:(?<hours>\d+(?:[.,]\d+)?) ?(?:h|hrs?|hours?|std|stunden?|heures?)(?!\p{L})\.?(?:,? ?(?:and |und |et )?(?<over>\d{1,2})(?![\d.,:])(?: ?${MINUTES})?)?|(?<minutes>\d+) ?${MINUTES})`, "iu");

/** A time of day in minutes, and by a clock of twelve hours, as a programme says "1.15" after "12.30". */
function dayMinutes(time: string): number {
  const [hours = 0, minutes = 0] = (time.match(/\d+/gu) ?? []).map(Number);
  const isLate = /p\.?m/iu.test(time);
  return ((/[ap]\.?m/iu.test(time) ? hours % 12 : hours) + (isLate ? 12 : 0)) * HOUR + minutes;
}
const minutesOf = (time: string): number => dayMinutes(time) % HALF_DAY;
/** Whether a time is no later in the day than another above it, as where a new day begins. */
const isBack = (a: Part, b: Part): boolean => dayMinutes(b.begins) <= dayMinutes(a.begins);
/** How long it is from one time to another. */
const between = (from: number, to: number): number => (to - from + HALF_DAY) % HALF_DAY;

const timeAt = (text: string): string | null => TIME.exec(text)?.[0].trim() ?? null;

/** The times a cell starts with, "10.10–10.40" or "10.10", and the words after them; null for any other cell. */
function timesIn(cell: string): { readonly begins: string; readonly ends: string | null; readonly rest: string } | null {
  const text = cell.trim();
  const begins = timeAt(text);
  if (begins === null) return null;
  const after = text.slice(begins.length);
  const to = TO.exec(after)?.[0];
  const ends = to === undefined ? null : timeAt(after.slice(to.length));
  return { begins, ends, rest: ends === null ? after : after.slice((to ?? "").length + ends.length) };
}

/** The length a cell says, in minutes: "45 minutes", "1 h 30", or a number alone, of `per` minutes each. */
function lengthIn(cell: string, per: number): { readonly long: number; readonly lasts: string } | null {
  const text = cell.trim();
  if (BARE.test(text)) return { long: Math.round(Number(text.replace(",", ".")) * per), lasts: `${text} ${per === HOUR ? "hour" : "minute"}${text === "1" ? "" : "s"}` };
  const said = LONG.exec(text);
  if (said === null) return null;
  const { hours = "0", over = "0", minutes = "0" } = said.groups ?? {};
  return { long: Math.round(Number(hours.replace(",", ".")) * HOUR) + Number(over) + Number(minutes), lasts: said[0].trim() };
}

/** A row's part by the cells of `form`; null where it says no time. */
function partOf(place: Place, { begin, end, long, per, name }: Form): Part | null {
  const cells = place.cells ?? [];
  const times = timesIn(cells[begin] ?? "");
  if (times === null) return null;
  const own = end === null ? null : end === begin ? times.ends : (timesIn(cells[end] ?? "")?.begins ?? null);
  const said = long === null || place.formulas?.has(long) === true ? null : lengthIn(long === begin ? times.rest : (cells[long] ?? ""), per);
  const from = minutesOf(times.begins);
  const to = own === null ? (said === null ? null : (from + said.long) % HALF_DAY) : minutesOf(own);
  return {
    place, from, begins: times.begins, to,
    ends: own ?? (to === null ? "" : clockLike(to, times.begins)),
    long: said?.long ?? null, lasts: said?.lasts ?? "",
    name: (name === null ? "" : (cells[name] ?? "")).trim() || times.rest.replace(/^[^\p{L}\p{N}]+/u, "").trim(),
  };
}

/** A time that no cell gives, written as `like` is. */
function clockLike(minutes: number, like: string): string {
  const [, hours = "", by = "."] = /^(\d+)(\D{1,3}?)\d/u.exec(like) ?? [];
  const late = Number(hours) >= 12 || minutes < minutesOf(like) ? 12 : 0;
  return `${String(Math.floor(minutes / HOUR) + late).padStart(hours.startsWith("0") ? 2 : 1, "0")}${by}${String(minutes % HOUR).padStart(2, "0")}`;
}

/** Dates look like times, "01.03–05.03", but for the minutes that no month has. */
const isClock = (parts: readonly Part[]): boolean => parts.some((p) => /[:h]|m\b/iu.test(p.begins) || Number(/\d+$/u.exec(p.begins)?.[0] ?? 1) % 100 > 12 || /[.]00$/u.test(p.begins));

const fits = (p: Part): boolean | null => (p.to === null || p.long === null ? null : between(p.from, p.to) === p.long);

/** Each two parts that stand one right after the other, with whether the second begins as the first ends. */
const pairsOf = (rows: readonly (Part | null)[]): { readonly a: Part; readonly b: Part; readonly by: number }[] =>
  rows.flatMap((a, k) => {
    const b = rows[k + 1];
    return a === null || a.to === null || b === null || b === undefined ? [] : [{ a, b, by: between(a.to, b.from) }];
  });

interface Programme {
  readonly form: Form;
  readonly isLong: boolean;
  readonly isJoined: boolean;
  /** Whether it goes over several days, each of which begins anew. */
  readonly hasDays: boolean;
}

/** How a table or list says the times of its parts, where they fit each other: by their lengths, and one after the other. */
function formOf(rows: readonly Place[]): Programme | null {
  const columns = Array.from({ length: Math.max(0, ...rows.map((r) => r.cells?.length ?? 0)) }, (_, k) => k);
  const having = (k: number): number => rows.filter((r) => timesIn(r.cells?.[k] ?? "") !== null).length;
  const begin = columns.find((k) => having(k) >= LENGTHS);
  if (begin === undefined) return null;
  const ranged = rows.filter((r) => (timesIn(r.cells?.[begin] ?? "")?.ends ?? null) !== null).length;
  const end = ranged >= LENGTHS ? begin : (columns.find((k) => k > begin && having(k) >= LENGTHS) ?? null);
  const read = (form: Form): (Part | null)[] => rows.map((r) => partOf(r, form));
  /** Whether each part begins as the one above it ends, but for those that begin a day. */
  const joins = (form: Form): { readonly isJoined: boolean; readonly hasDays: boolean } => {
    const pairs = pairsOf(read(form));
    const days = pairs.filter((p) => p.by !== 0);
    const joints = pairs.length - days.length;
    return { isJoined: joints >= JOINTS && days.length * 2 <= joints && days.every((p) => isBack(p.a, p.b)), hasDays: days.length > 0 };
  };
  const isLength = (form: Form): boolean => {
    const parts = read(form).flatMap((p) => (p === null || fits(p) === null ? [] : [p]));
    // Numbers alone may be of anything: that they are lengths, more of them show, and not all the same.
    const bare = form.long !== begin && parts.every((p) => BARE.test(p.place.cells?.[form.long ?? 0]?.trim() ?? ""));
    return parts.length >= (bare ? JOINTS : LENGTHS) && parts.every((p) => fits(p) === true) && (!bare || new Set(parts.map((p) => p.long)).size > 1);
  };
  const plain: Form = { begin, end, long: null, per: 1, name: null };
  const forms = columns.flatMap((long): Form[] => [1, HOUR].map((per) => ({ ...plain, long, per })));
  const timed = forms.find((f) => (end === null ? joins(f).isJoined : isLength(f))) ?? plain;
  // What names a part is another in each row, where the day or the room is not.
  const kinds = (k: number): number => new Set(rows.map((r) => r.cells?.[k]?.trim() ?? "").filter((c) => /\p{L}/u.test(c))).size;
  const [name = null] = columns.filter((k) => k !== begin && k !== end && k !== timed.long && kinds(k) > 0).toSorted((a, b) => kinds(b) - kinds(a));
  const form: Form = { ...timed, name };
  if (!isClock(read(form).flatMap((p) => p ?? []))) return null;
  const joined = joins(form);
  return form.long === null && !joined.isJoined ? null : { form, isLong: end !== null && form.long !== null, ...joined };
}

/** The tables, and the lines that begin with a time and stand one after the other, as rows of one cell. */
function programmesOf(places: readonly Place[]): (readonly Place[])[] {
  const runs: Place[][] = [];
  let isOpen = false;
  for (const p of places) {
    const isTimed = p.cells === undefined && p.kind !== "unseen" && timesIn(p.text) !== null;
    if (isTimed && isOpen) runs.at(-1)?.push({ ...p, cells: [p.text] });
    else if (isTimed) runs.push([{ ...p, cells: [p.text] }]);
    isOpen = isTimed;
  }
  return [...rowsOf(places).values(), ...runs.filter((r) => r.length >= LENGTHS)];
}

/** Whether two parts of one time are told apart by more than their names, as by the room each is in: they are to run at once. */
const areBeside = (a: Part, b: Part, { begin, end, long, name }: Form): boolean =>
  a.from === b.from && a.to === b.to && (b.place.cells ?? []).some((c, k) => ![begin, end, long, name].includes(k) && c.trim() !== "" && c.trim() !== (a.place.cells?.[k] ?? "").trim());

/** What of the times of a programme fitted before and does not now, by the places of a file before and after a save. */
export function untimedIn(before: readonly Place[], after: readonly Place[]): Untimed[] {
  const olds = programmesOf(before).flatMap((rows) => {
    const read = formOf(rows);
    return read === null ? [] : [{ ...read, rows, ids: new Set(rows.map((r) => r.id)), texts: new Set(rows.map((r) => r.text)) }];
  });
  if (olds.length === 0) return [];
  return programmesOf(after).flatMap((rows): Untimed[] => {
    const shared = (o: (typeof olds)[number]): number => rows.filter((r) => o.ids.has(r.id)).length;
    const old = olds.toSorted((a, b) => shared(b) - shared(a))[0];
    if (old === undefined || shared(old) === 0 || rows.every((r) => old.texts.has(r.text)) && rows.length === old.rows.length) return [];
    const { form, isLong, isJoined, hasDays } = old;
    const read = rows.map((r) => partOf(r, form));
    const parts = read.flatMap((p) => p ?? []);
    const heads = (all: readonly Place[]): string => [form.begin, form.end, form.long].map((k) => (k === null || timesIn(all[0]?.cells?.[form.begin] ?? "") !== null ? "" : (all[0]?.cells?.[k] ?? ""))).join("|");
    if ((rows[0]?.cells?.length ?? 0) !== (old.rows[0]?.cells?.length ?? 0) || heads(rows) !== heads(old.rows)) return [];
    const told = (p: Part, last?: Part) => ({ place: p.place, name: p.name, begins: p.begins, ends: p.ends, lasts: p.lasts, before: last?.name ?? "", until: last?.ends ?? "" });
    const long = isLong ? parts.filter((p) => fits(p) === false) : [];
    const pairs = isJoined ? pairsOf(read).filter((p) => !hasDays || !isBack(p.a, p.b)) : [];
    const [apart, over] = [pairs.filter((p) => p.by > 0 && p.by < HALF_DAY / 2), pairs.filter((p) => p.by >= HALF_DAY / 2 && !areBeside(p.a, p.b, form))];
    // Where most parts stand apart now, and not beside one alone that was moved, it is another sort of table.
    const isOther = apart.length + over.length > Math.max(2, pairs.length / 2);
    return [
      ...(long.length === 0 ? [] : [{ kind: "long" as const, isDays: false, column: form.begin, parts: long.map((p) => told(p)) }]),
      ...(over.length === 0 || isOther ? [] : [{ kind: "over" as const, isDays: false, column: form.begin, parts: over.map(({ a, b }) => told(b, a)) }]),
      ...(apart.length === 0 || isOther ? [] : [{ kind: "free" as const, isDays: false, column: form.begin, parts: apart.map(({ a, b }) => told(b, a)) }]),
    ];
  });
}
