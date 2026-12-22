// A sheet's page settings in words, each said and read back in one form: "A4", "2 pages tall", "margins 0.5 in",
// `header "&CStock"`. book.md's lines are made of them.
import { formatA1, parseA1, type PageMargins, type PageSettings } from "@agentic-office/types";
import { NORMAL_EDGE, NORMAL_MARGINS } from "../sml/index.ts";
import { decodedLines } from "../sml/strings.ts";
import { paperNamed, paperSizeOf } from "./papers.ts";

/** Excel's longest header or footer, codes counted. */
const TEXT_MAX = 255;
const COUNTS = ["one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten"];

interface PageWord {
  readonly key: keyof PageSettings;
  /** The setting in words; null where the sheet has none of its own. */
  readonly say: (page: PageSettings) => string | null;
  /** What the words set; null where they say another setting. */
  readonly read: (words: string) => Partial<PageSettings> | null;
}

function word<K extends keyof PageSettings>(
  key: K,
  say: (v: NonNullable<PageSettings[K]>) => string,
  read: (words: string) => PageSettings[K] | undefined,
): PageWord {
  return {
    key,
    say: (page) => {
      const v = page[key];
      return v === null ? null : say(v as NonNullable<PageSettings[K]>);
    },
    read: (words) => {
      const v = read(words);
      return v === undefined ? null : ({ [key]: v } as Partial<PageSettings>);
    },
  };
}

/** "one page wide", "3 pages tall". */
const pages = (n: number, way: "wide" | "tall"): string => (n === 1 ? `one page ${way}` : `${n} pages ${way}`);

/** The count of "one page wide", "1 page wide" or "3 pages wide"; undefined for other words. */
export function pagesRead(words: string, way: "wide" | "tall"): number | undefined {
  const m = new RegExp(`^(\\d{1,4}|${COUNTS.join("|")}) pages? ${way}$`, "u").exec(words)?.[1];
  const n = m === undefined ? 0 : COUNTS.includes(m) ? COUNTS.indexOf(m) + 1 : Number(m);
  return n > 0 ? n : undefined;
}

const INCH = { in: 1, inch: 1, inches: 1, cm: 2.54, mm: 25.4, pt: 72 } as const;
const LENGTH = String.raw`(\d+(?:\.\d+)?|\.\d+) ?(in|inch|inches|cm|mm|pt)`;
const inches = (n: string, unit: string): number => Number(n) / INCH[unit as keyof typeof INCH];
const near = (a: number, places: number): number => Number(a.toFixed(places));

/** Inches as they were set: in centimetres where those are the round number. */
function length(n: number): string {
  if (Math.abs(near(n, 2) - n) < 1e-6) return `${near(n, 2)} in`;
  const cm = n * INCH.cm;
  return Math.abs(near(cm, 2) - cm) < 1e-4 ? `${near(cm, 2)} cm` : `${near(n, 3)} in`;
}

const SIDES = ["top", "right", "bottom", "left"] as const;
const PRESETS: Readonly<Record<string, PageMargins | null>> = {
  normal: null,
  narrow: { top: 0.75, right: 0.25, bottom: 0.75, left: 0.25 },
  wide: { top: 1, right: 1, bottom: 1, left: 1 },
};

/** Excel's own for a new sheet is no setting. */
const unless = <T extends object>(normal: T, said: T): T | null =>
  (Object.keys(normal) as (keyof T)[]).every((k) => said[k] === normal[k]) ? null : said;

const marginWords = (m: PageMargins): string =>
  SIDES.every((s) => m[s] === m.top)
    ? `margins ${length(m.top)}`
    : `margins ${SIDES.map((s) => `${length(m[s])} ${s}`).join(", ")}`;

function marginsRead(words: string): PageMargins | null | undefined {
  const preset = PRESETS[/^(\w+) margins$/u.exec(words)?.[1] ?? ""];
  if (preset !== undefined) return preset;
  const said = /^margins (.+)$/u.exec(words)?.[1];
  if (said === undefined) return undefined;
  const all = new RegExp(`^${LENGTH}$`, "u").exec(said);
  if (all !== null) {
    const n = inches(all[1] ?? "", all[2] ?? "");
    return unless(NORMAL_MARGINS, { top: n, right: n, bottom: n, left: n });
  }
  const out: Record<string, number> = {};
  for (const part of said.split(/, ?| and /u)) {
    const m = new RegExp(`^${LENGTH} (top|right|bottom|left)$`, "u").exec(part.trim());
    if (m === null) return undefined;
    out[m[3] ?? ""] = inches(m[1] ?? "", m[2] ?? "");
  }
  return unless(NORMAL_MARGINS, { ...NORMAL_MARGINS, ...out });
}

const EDGE = new RegExp(`^header ${LENGTH} and footer ${LENGTH} from the edge$`, "u");
function edgeRead(words: string): PageSettings["edge"] | undefined {
  const m = EDGE.exec(words);
  if (m === null) return undefined;
  const edge = { header: inches(m[1] ?? "", m[2] ?? ""), footer: inches(m[3] ?? "", m[4] ?? "") };
  return unless<NonNullable<PageSettings["edge"]>>(NORMAL_EDGE, edge);
}

/** "A1:F40, H1:K9", or the formula of a name that gives the cells, which stays as it is. */
function areaRead(words: string): string | undefined {
  const said = /^prints only (.+)$/u.exec(words)?.[1]?.trim();
  if (said === undefined || said.startsWith("=")) return said;
  const parts = said.split(/, ?/u).flatMap((p) => {
    const at = parseA1(p.replaceAll("$", "").toUpperCase());
    return at.ok && at.sheet === null ? [formatA1(at.range, null)] : [];
  });
  return parts.length === said.split(/, ?/u).length ? parts.join(", ") : undefined;
}

/** The text between the quotes: as JSON writes it, or as typed where that does not read. */
function quoted(words: string, label: string): string | undefined {
  if (!words.startsWith(`${label} "`) || !words.endsWith('"') || words.length < label.length + 3) return undefined;
  const typed = words.slice(label.length + 1);
  let text: unknown;
  try {
    text = JSON.parse(typed);
  } catch {
    text = typed.slice(1, -1);
  }
  return typeof text === "string" && text.length <= TEXT_MAX ? decodedLines(text) : undefined;
}
type TextKey = "header" | "footer" | "firstHeader" | "firstFooter" | "evenHeader" | "evenFooter";
const text = (key: TextKey, label: string): PageWord =>
  word(
    key,
    (v) => `${label} ${JSON.stringify(v)}`,
    (w) => quoted(w, label),
  );

/** A setting that is one of a few words: the word of each value. */
function choice<K extends keyof PageSettings>(
  key: K,
  words: readonly (readonly [NonNullable<PageSettings[K]>, string])[],
): PageWord {
  return word(
    key,
    (v) => words.find(([x]) => x === v)?.[1] ?? "",
    (w) => words.find(([, said]) => said === w.replace(/^centered/u, "centred"))?.[0],
  );
}

const PAGE_WORDS: readonly PageWord[] = [
  word(
    "area",
    (v) => `prints only ${v}`,
    (w) => areaRead(w),
  ),
  word("paper", (v) => paperNamed(v).name, paperSizeOf),
  word(
    "wide",
    (v) => pages(v, "wide"),
    (w) => pagesRead(w, "wide"),
  ),
  word(
    "tall",
    (v) => pages(v, "tall"),
    (w) => pagesRead(w, "tall"),
  ),
  word(
    "scale",
    (v) => `scale ${v}%`,
    (w) => {
      const n = Number(/^scale (\d{2,3}) ?%$/u.exec(w)?.[1] ?? 0);
      return n === 100 ? null : n >= 10 && n <= 400 ? n : undefined;
    },
  ),
  word("margins", marginWords, marginsRead),
  word("edge", (v) => `header ${length(v.header)} and footer ${length(v.footer)} from the edge`, edgeRead),
  text("header", "header"),
  text("footer", "footer"),
  text("firstHeader", "first page header"),
  text("firstFooter", "first page footer"),
  text("evenHeader", "even page header"),
  text("evenFooter", "even page footer"),
  choice("centred", [
    ["across", "centred across the page"],
    ["down", "centred down the page"],
    ["both", "centred on the page"],
  ]),
  choice("gridlines", [[true, "gridlines printed"]]),
  choice("headings", [[true, "row and column headings printed"]]),
  choice("acrossFirst", [[true, "pages across, then down"]]),
  choice("blackWhite", [[true, "black and white"]]),
  choice("draft", [[true, "draft quality"]]),
  choice("notes", [
    ["asDisplayed", "notes printed as displayed"],
    ["atEnd", "notes printed at the end"],
  ]),
  choice("errors", [
    ["blank", "errors printed as blanks"],
    ["dash", "errors printed as --"],
    ["NA", "errors printed as #N/A"],
  ]),
  word(
    "numberFrom",
    (v) => `page numbers from ${v}`,
    (w) => {
      const m = /^page numbers from (-?\d{1,5})$/u.exec(w);
      return m === null ? undefined : Number(m[1]);
    },
  ),
];

/** What a sheet's settings set beside `one page wide` and `landscape`, each in its words, by setting. */
export const pageSaid = (page: PageSettings): ReadonlyMap<keyof PageSettings, string> =>
  new Map(PAGE_WORDS.flatMap((w) => {
    const said = w.say(page);
    return said === null ? [] : [[w.key, said] as const];
  }));

/** The setting some words give, or null where no setting is said so. */
export function pageRead(words: string): Partial<PageSettings> | null {
  for (const w of PAGE_WORDS) {
    const read = w.read(words);
    if (read !== null) return read;
  }
  return null;
}

/** The settings of `now` whose words differ from those of `was`: null for one that went. */
export function pageChanges(was: PageSettings, now: PageSettings): Partial<PageSettings> {
  const [before, after] = [pageSaid(was), pageSaid(now)];
  return Object.fromEntries(
    PAGE_WORDS.flatMap(({ key }) => (before.get(key) === after.get(key) ? [] : [[key, now[key]]])),
  );
}
