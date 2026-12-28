// A chart's categories and values as an agent types them. The folder writes ` · ` between two; commas, bars, tabs and
// semicolons part them as well, and spaces part values. A line that reads two ways, `1,200, 1,350` as two values or as
// four, `Goole, quay` as one name or as two, is read by what the chart's other lines hold: one value a category.
import { asksStart, seriesAsks, type SeriesAsks } from "../chart-series-asks.ts";
import { chartNumber, EMPTY_POINT } from "./chart-number.ts";
import { lineTail } from "./parse-line.ts";

/** An item as render.ts lists it, a ` · ` of its own no end of it. */
const itemIn = (typed: string): string => lineTail(typed).replaceAll(" \\· ", " · ");

/** A list as a line holds it; `cut`: it ends `and N more …`, whose items are not shown. */
export interface ChartList {
  readonly list: readonly string[];
  readonly cut: boolean;
}

/** A series' values as its line holds them. */
export interface SeriesValues {
  readonly values: readonly string[];
  readonly cut: boolean;
  /** Why they read more than one way with nothing to tell which, with what to write; absent where they do not. */
  readonly unread?: string;
  /** Which way they are read, where another would do too. */
  readonly readAs?: string;
}

export interface ChartLists {
  readonly categories: ChartList | null;
  readonly series: readonly SeriesValues[];
}

/** One way a line reads: its items, and whether each of a series' is a value. */
interface Reading {
  readonly items: readonly string[];
  readonly sound: boolean;
}

/** What parts two items where no ` · ` does, the surest first: a line with a bar in it is parted by its bars alone. */
const PARTS: readonly RegExp[] = [/\s*\|\s*/u, /\s*\t\s*/u, /\s*;\s*/u];
const QUOTED = /^"[^"]*"(?:\s*,\s*"[^"]*")+$/u;

const trimmed = (items: readonly string[]): string[] => items.map((x) => x.trim());
/** The items with no empty one after a mark at the list's end. */
const closed = (items: readonly string[]): readonly string[] =>
  items.length > 1 && items.at(-1) === "" ? items.slice(0, -1) : items;

/** The ways a line with no ` · ` parts into items, as itself first. */
function waysOf(typed: string, values: boolean): readonly (readonly string[])[] {
  const t = /^\[(.*)\]$/u.exec(typed.trim())?.[1] ?? typed.trim();
  const whole = values ? t : typed.trim();
  if (QUOTED.test(t)) return [[...t.matchAll(/"([^"]*)"/gu)].map((m) => m[1] ?? "")];
  const by = PARTS.find((re) => re.test(t));
  if (by !== undefined) {
    const items = trimmed(t.replace(/^\|\s*|\s*\|$/gu, "").split(by));
    return values ? [items, closed(items)] : [[whole], items, closed(items)];
  }
  const commas = [t.split(/,\s+/u), t.split(",")].map(trimmed).flatMap((x) => [x, closed(x)]);
  const spaces = t.split(/\s+/u);
  const spaced = values && spaces.every((x) => chartNumber(x) != null);
  return [[whole], ...commas, ...(spaced ? [spaces] : [])];
}

/** The ways a line reads, one a count of items, the sound ones before the others. */
function readingsOf(typed: string, values: boolean): readonly Reading[] {
  const all = waysOf(typed, values).map((items) => ({
    items: items.map((x) => (values && x === "" ? EMPTY_POINT : itemIn(x))),
    sound: !values || items.every((x) => chartNumber(x) !== undefined),
  }));
  const ranked = [...all.filter((r) => r.sound), ...all.filter((r) => !r.sound)];
  return ranked.filter((r, i) => ranked.findIndex((x) => x.items.length === r.items.length) === i);
}

/** A line the folder writes: parted at each ` · `, a series' at each `·`, its last part `and N more …` taken off. */
function written(typed: string, values: boolean): ChartList {
  const parts = typed.trim() === "" ? [] : trimmed(typed.split(values ? "·" : " · "));
  const cut = /^and \d+ more /u.test(parts.at(-1) ?? "");
  const list = (cut ? parts.slice(0, -1) : parts).map((x) => (values && x === "" ? EMPTY_POINT : itemIn(x)));
  return { list, cut };
}

const said = (r: Reading): string => `${r.items.length} (${r.items.join(" · ")})`;
const counted = (n: number): string => `${n} ${n === 1 ? "category" : "categories"}`;
const longest = (rs: readonly Reading[]): Reading | undefined =>
  rs.toSorted((a, b) => b.items.length - a.items.length)[0];

/** A categories line's readings, the one most of the chart's series have values for first. */
interface Names {
  readonly typed: string;
  readonly read: Reading;
  /** Another count of names that every series has values for too; null with none. */
  readonly other: Reading | null;
  /** The line is the folder's own, which holds one name. */
  readonly own: boolean;
}

type Values = ChartList | readonly Reading[];
const isList = (v: Values): v is ChartList => "list" in v;

function namesOf(typed: string, series: readonly Values[], own: boolean): Names | null {
  const met = (r: Reading): number =>
    series.filter((s) =>
      isList(s) ? s.list.length === r.items.length : s.some((x) => x.sound && x.items.length === r.items.length),
    ).length;
  const more = own ? 1 : -1;
  const [read, next] = readingsOf(typed, false).toSorted(
    (a, b) => met(b) - met(a) || more * (a.items.length - b.items.length),
  );
  if (read === undefined) return null;
  const other = next !== undefined && series.length > 0 && met(next) === series.length ? next : null;
  return { typed: typed.trim(), read, other, own };
}

/** A series' values for `n` categories; null for a chart with no line of them. */
function valuesFor(typed: string, readings: readonly Reading[], n: number | null, names: Names | null): SeriesValues {
  const as = (r: Reading | undefined): SeriesValues => ({ values: r?.items ?? [], cut: false });
  const none = (unread: string): SeriesValues => ({ values: [typed], cut: false, unread });
  const fits = readings.find((r) => r.items.length === n);
  const sound = readings.filter((r) => r.sound);
  if (fits?.sound !== true)
    return n !== null && sound.length > 1
      ? none(
          `"${typed}" reads as ${sound.map(said).join(" or ")} values, and the chart has ${counted(n)}: write one value a category with \` · \` between two`,
        )
      : as(longest(sound) ?? fits ?? longest(readings));
  const other = sound.find((r) => r.items.length === names?.other?.items.length);
  if (names === null || other === undefined) return as(fits);
  return names.own
    ? none(
        `"${typed}" reads as ${said(fits)} or ${said(other)} values, and "${names.typed}" as ${fits.items.length} or ${counted(other.items.length)}: write \` · \` between two, and one number without its commas`,
      )
    : {
        ...as(fits),
        readAs: `"${typed}" is read as ${said(fits)} values, one a category; one number is written without commas`,
      };
}

/**
 * The lists of a chart's lines. `folder`: the lists as the folder's own lines hold them (folderLists): its line of one
 * category may hold a comma, and its one value is the number it shows.
 */
export function chartLists(
  categories: string | null,
  series: readonly string[],
  folder: ReadonlySet<string> = new Set(),
): ChartLists {
  const read = series.map((s): Values =>
    s.trim() === "" || s.includes("·") || folder.has(s.trim()) ? written(s, true) : readingsOf(s, true),
  );
  const listed = categories === null || categories.trim() === "" || categories.includes(" · ");
  const names = listed ? null : namesOf(categories, read, folder.has(categories.trim()));
  const cats =
    names !== null ? { list: names.read.items, cut: false } : categories === null ? null : written(categories, false);
  return {
    categories: cats,
    series: read.map((v, i) =>
      isList(v)
        ? { values: v.list, cut: v.cut }
        : valuesFor((series[i] ?? "").trim(), v, cats?.list.length ?? null, names),
    ),
  };
}

const CATEGORIES = /^categories: ?(.*)$/u;
/** A series line: its name, what may stand before its `: ` as a piece line's facts do, and its values with their asks. */
const SERIES = /^series "(.*)"(?:(?: ·|,)? ([^"]*?))? *: ?(.*)$/u;
const COLOUR = /^colou?r:?\s+(.+)$/iu;

export interface SeriesLine {
  readonly name: string;
  readonly colour: string | null;
  readonly asks: SeriesAsks;
  /** Its values as typed. */
  readonly typed: string;
}

interface Asked {
  readonly colour?: string;
  readonly asks?: SeriesAsks;
}

/** What one ` · `-part of a series line asks, a colour of words no colour's name too; null for a value. */
function askIn(part: string): Asked | null {
  const { asks, left } = seriesAsks(part);
  if (left === "" && part !== "") return asked(asks);
  const colour = COLOUR.exec(part)?.[1];
  return colour === undefined ? null : { colour: colour.trim() };
}
const asked = ({ colour, ...asks }: SeriesAsks): Asked => ({ asks, ...(colour === undefined ? {} : { colour }) });

/** The asks at the end of a line's values, and those values: `10 · 20 · as line`, or `10 · 20, as line`. */
function asksAfter(typed: string): { readonly asked: Asked[]; readonly values: string } {
  const parts = typed.split("·");
  const all: Asked[] = [];
  for (;;) {
    const last = askIn((parts.at(-1) ?? "").trim());
    if (last === null) break;
    all.unshift(last);
    parts.pop();
  }
  const end = parts.pop() ?? "";
  const at = asksStart(end);
  const { asks, left } = seriesAsks(end.slice(at));
  if (at === 0 || at === end.length || left !== "") return { asked: all, values: [...parts, end].join("·").trimEnd() };
  return { asked: [asked(asks), ...all], values: [...parts, end.slice(0, at).replace(/[\s,;]+$/u, "")].join("·") };
}

/** A series line's name, its asks and its values as typed; null for any other line. */
export function seriesLine(s: string): SeriesLine | null {
  const m = SERIES.exec(s);
  if (m === null) return null;
  const before = trimmed((m[2] ?? "").split(/ · |, /u)).filter((x) => x !== "");
  const early = before.flatMap((x) => askIn(x) ?? []);
  if (early.length < before.length) return null;
  const after = asksAfter(m[3] ?? "");
  const all = [...early, ...after.asked];
  return {
    name: m[1] ?? "",
    colour: all.findLast((x) => x.colour !== undefined)?.colour ?? null,
    asks: all.reduce<SeriesAsks>((to, x) => ({ ...to, ...x.asks }), {}),
    typed: after.values,
  };
}

/** The lists the chart lines of the folder's own files hold, as typed there. */
export function folderLists(files: Iterable<string>): ReadonlySet<string> {
  const out = new Set<string>();
  for (const text of files)
    for (const raw of text.split("\n")) {
      const l = raw.trim();
      const typed = CATEGORIES.exec(l)?.[1] ?? seriesLine(l)?.typed;
      if (typed !== undefined) out.add(typed.trim());
    }
  return out;
}
