// Dates a save's own words add that the file gives nowhere: a date no source gives reads as fact, so the receipt of a
// save of each format names each, and the agent checks it came from the request. A date is read with its month by name
// (16 July 2027, July 16, 2027, 16 July, July 2027), as 2027-07-16, or in digits with slashes, 16/07/2027 read either
// way round. A date the new words give matches one of the file's on what they give: "July 2027" matches 16 July 2027,
// and a year left out on either side matches any year. A number that a word naming a thing by its number comes right
// before is that thing's number, not a day: "Unit 15 Dec estimate" is unit 15's December estimate, and "Room 4, 9 May"
// still gives 9 May. A number after a month's name with decimals, thousands or a % is that month's figure, and one over
// 31 no day: "November 26.0%, January 34".

const MONTHS = [
  "Jan",
  "Feb",
  "Mar",
  "Apr",
  "May",
  "Jun",
  "Jul",
  "Aug",
  "Sep",
  "Oct",
  "Nov",
  "Dec",
] as const;
const MONTH =
  "(January|February|March|April|May|June|July|August|September|October|November|December|(?:Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)\\.?)";
const DAY = "(\\d{1,2})(?:st|nd|rd|th)?";
/** What makes the digits before it a figure: its decimals or thousands, or a percent sign. */
const FIGURE = "[.,]\\d|\\s?%";
const DATE = new RegExp(
  [
    `(?<!\\d[.,])\\b${DAY} ${MONTH}(?:,? (\\d{4}))?(?![\\p{L}\\p{N}])`,
    `\\b${MONTH} ${DAY}(?:,? (\\d{4}))?(?![\\p{L}\\p{N}]|${FIGURE})`,
    `\\b${MONTH} (\\d{4})(?!\\p{N}|${FIGURE})`,
    "\\b(\\d{4})-(\\d{2})-(\\d{2})(?!\\p{N})",
    "\\b(\\d{1,2})/(\\d{1,2})/(\\d{4}|\\d{2})(?!\\p{N})",
  ].join("|"),
  "gu",
);

/** A date as words give it: each part null where they leave it out. */
interface Day {
  readonly y: number | null;
  readonly m: number;
  readonly d: number | null;
}

const monthOf = (name: string): number => MONTHS.findIndex((m) => name.startsWith(m)) + 1;
const num = (s: string | undefined): number | null => (s === undefined ? null : Number(s));
const year = (s: string | undefined): number | null =>
  s === undefined ? null : s.length === 2 ? 2000 + Number(s) : Number(s);

/** The days a match can mean: one, or two for digits with slashes, read day first and month first. */
function daysOf(g: readonly (string | undefined)[]): Day[] {
  const [, d1, m1, y1, m2, d2, y2, m3, y3, iy, im, id, a, b, sy] = g;
  if (m1 !== undefined) return [{ y: num(y1), m: monthOf(m1), d: num(d1) }];
  if (m2 !== undefined) return [{ y: num(y2), m: monthOf(m2), d: num(d2) }];
  if (m3 !== undefined) return [{ y: num(y3), m: monthOf(m3), d: null }];
  if (iy !== undefined) return [{ y: num(iy), m: Number(im), d: num(id) }];
  const [p, q, y] = [Number(a), Number(b), year(sy)];
  return [
    ...(q >= 1 && q <= 12 ? [{ y, m: q, d: p }] : []),
    ...(p >= 1 && p <= 12 && p !== q ? [{ y, m: p, d: q }] : []),
  ];
}

/** Whether it reads as a date: a month, a day up to 31, a year a document speaks of. */
const isDay = ({ y, m, d }: Day): boolean => m >= 1 && m <= 12 && (d === null || (d >= 1 && d <= 31)) && (y === null || (y >= 1500 && y < 2200));

/** Words that name a thing by the number written after them, as a unit, a bay or a room is named. */
const THINGS =
  "unit bay room flat apartment apt suite lot plot block building floor level phase stage site zone area tank bed ward gate dock berth pier platform stand bin box item no. number line row column table page section chapter part store shop route team group class grade machine pump field stall locker desk seat";
const NUMBERED = new RegExp(
  `(?:#|(?<![\\p{L}\\p{N}])(?:${THINGS.split(" ")
    .map((w) => w.replace(".", "\\."))
    .join("|")})\\.? )$`,
  "iu",
);

/** Each date the text gives, as written, with the days it can mean. */
function datesIn(text: string): { readonly text: string; readonly days: Day[] }[] {
  const out: { text: string; days: Day[] }[] = [];
  const re = new RegExp(DATE.source, DATE.flags);
  for (let m = re.exec(text); m !== null; m = re.exec(text)) {
    // A thing's number read as a day: the words after it are read again, as "Dec 2027" may still be a date.
    const day = m[1];
    if (day !== undefined && NUMBERED.test(text.slice(0, m.index))) {
      re.lastIndex = m.index + day.length;
      continue;
    }
    const days = daysOf([...m]).filter(isDay);
    if (days.length > 0) out.push({ text: m[0], days });
  }
  return out;
}

/** The dates the texts give, as written, each once. */
export const dateTexts = (texts: readonly string[]): string[] => [...new Set(texts.flatMap((t) => datesIn(t).map((x) => x.text)))];

/** Where the date `text` gives stands in time, by its first day; null for one with no year, or read two ways. */
export function timeOf(text: string): number | null {
  const [day, ...others] = datesIn(text)[0]?.days ?? [];
  if (day === undefined || day.y === null || others.length > 0) return null;
  return Date.UTC(day.y, day.m - 1, day.d ?? 1);
}

/** The file gives `x` where one of its days agrees on each part `x` gives. */
const given = (x: Day, file: readonly Day[]): boolean =>
  file.some(
    (f) =>
      f.m === x.m && (x.d === null || f.d === x.d) && (x.y === null || f.y === null || f.y === x.y),
  );

/** Words, or a date in them, at a place of the file: "body.md line 4", "Orders!C2". */
export interface Placed {
  readonly at: string;
  readonly text: string;
}

/**
 * Each date the save's words give that the file before it gives nowhere, once a place: `added` is each place's new
 * words, `file` every text the file held before the save, not read where the words give no date.
 */
export function unsourcedDates(added: readonly Placed[], file: Iterable<string>): Placed[] {
  const dates = added.flatMap(({ at, text }) => datesIn(text).map((x) => ({ at, ...x })));
  if (dates.length === 0) return [];
  const known = [...file].flatMap((t) => datesIn(t).flatMap((x) => x.days));
  const out = new Map<string, Placed>();
  for (const { at, text, days } of dates)
    if (!days.some((d) => given(d, known))) out.set(`${at}: ${text}`, { at, text });
  return [...out.values()];
}

/** At most this many places of one date are named; the rest are counted. */
const PLACES = 3;

/** The first places, a file's lines together, and how many more: "body.md lines 4, 9, 15 and 18 more". */
function placesText(ats: readonly string[]): string {
  const files = new Map<string, string[]>();
  for (const at of ats.slice(0, PLACES)) {
    const [, file = at, line] = /^(.+) line (\d+)$/u.exec(at) ?? [];
    files.set(file, [...(files.get(file) ?? []), ...(line === undefined ? [] : [line])]);
  }
  const named = [...files].map(([file, lines]) =>
    lines.length === 0 ? file : `${file} line${lines.length === 1 ? "" : "s"} ${lines.join(", ")}`,
  );
  const more = ats.length - PLACES;
  return `${named.join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
}

/**
 * The receipt's line for each date, in order: `body.md line 4: "9 May 2027"`, and one written in several places once,
 * with how many and the first of them, as it is one thing to check. A line given as text stays as it is.
 */
export function dateLines(found: readonly (Placed | string)[]): string[] {
  const at = new Map<string, string[]>();
  for (const f of found)
    if (typeof f !== "string") at.set(f.text, [...(at.get(f.text) ?? []), f.at]);
  return found.flatMap((f) => {
    if (typeof f === "string") return [f];
    const ats = at.get(f.text) ?? [];
    if (ats[0] !== f.at) return [];
    return ats.length === 1
      ? [`${f.at}: "${f.text}"`]
      : [`"${f.text}" in ${ats.length} places: ${placesText(ats)}`];
  });
}

/** The ↳ line of a pending change of the session's own, whose words the line above it holds already. */
const OWN_CHANGE = /^\s*↳ your (?:pending|accept|reject)/u;

/**
 * Each line of a folder's files that the file before the save did not hold, by file and line: the words a Word save
 * wrote, its runs, comments and notes alike, as `unsourcedDates` takes them, each once.
 */
export function addedLines(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): Placed[] {
  return [...now].flatMap(([path, text]) => {
    const had = new Set((base.get(path) ?? "").split("\n"));
    return text
      .split("\n")
      .flatMap((line, k) => (had.has(line) || OWN_CHANGE.test(line) ? [] : [{ at: `${path} line ${k + 1}`, text: line }]));
  });
}

/** The receipt's heading over those lines, and the lines under it; none where there are none. */
export const UNSOURCED =
  "Dates this save wrote that the file gives nowhere, each to check against the request:";
export const unsourcedSection = (found: readonly Placed[]): string[] =>
  found.length === 0 ? [] : [UNSOURCED, ...dateLines(found).map((l) => `- ${l}`)];
