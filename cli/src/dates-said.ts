// Dates a save's own words add that the file gives nowhere: a date no source gives reads as fact, so the receipt of a
// save of each format names each, and the agent checks it came from the request. A date is read with its month by name
// (16 July 2027, July 16, 2027, 16 July, July 2027), as 2027-07-16, or in digits with slashes, 16/07/2027 read either
// way round. A date the new words give matches one of the file's on what they give: "July 2027" matches 16 July 2027,
// and a year left out on either side matches any year. A number that a word naming a thing by its number comes right
// before is that thing's number, not a day: "Unit 15 Dec estimate" is unit 15's December estimate, and "Room 4, 9 May"
// still gives 9 May.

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
  "(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)\\.?";
const DAY = "(\\d{1,2})(?:st|nd|rd|th)?";
const DATE = new RegExp(
  [
    `\\b${DAY} ${MONTH}(?:,? (\\d{4}))?(?![\\p{L}\\p{N}])`,
    `\\b${MONTH} ${DAY}(?:,? (\\d{4}))?(?![\\p{L}\\p{N}])`,
    `\\b${MONTH} (\\d{4})(?!\\p{N})`,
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
    const days = daysOf([...m]).filter((d) => d.m >= 1 && d.m <= 12);
    if (days.length > 0) out.push({ text: m[0], days });
  }
  return out;
}

/** The file gives `x` where one of its days agrees on each part `x` gives. */
const given = (x: Day, file: readonly Day[]): boolean =>
  file.some(
    (f) =>
      f.m === x.m && (x.d === null || f.d === x.d) && (x.y === null || f.y === null || f.y === x.y),
  );

/**
 * Each date the save's words give that the file before it gives nowhere, as `where: "date"`, once a place: `added` is
 * each place's new words, `file` every text the file held before the save.
 */
export function unsourcedDates(
  added: readonly { readonly at: string; readonly text: string }[],
  file: readonly string[],
): string[] {
  const known = file.flatMap((t) => datesIn(t).flatMap((x) => x.days));
  const out = new Set<string>();
  for (const a of added)
    for (const x of datesIn(a.text))
      if (!x.days.some((d) => given(d, known))) out.add(`${a.at}: "${x.text}"`);
  return [...out];
}

/**
 * Each line of a folder's files that the file before the save did not hold, by file and line: the words a Word save
 * wrote, its runs, comments and notes alike, as `unsourcedDates` takes them.
 */
export function addedLines(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): { at: string; text: string }[] {
  return [...now].flatMap(([path, text]) => {
    const had = new Set((base.get(path) ?? "").split("\n"));
    return text
      .split("\n")
      .flatMap((line, k) => (had.has(line) ? [] : [{ at: `${path} line ${k + 1}`, text: line }]));
  });
}

/** The receipt's heading over those lines, and the lines under it; none where there are none. */
export const UNSOURCED =
  "Dates this save wrote that the file gives nowhere, each to check against the request:";
export const unsourcedSection = (lines: readonly string[]): string[] =>
  lines.length === 0 ? [] : [UNSOURCED, ...lines.map((l) => `- ${l}`)];
