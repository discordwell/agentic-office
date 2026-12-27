// A PDF's contents page and its bookmarks against the headings of the pages they lead to, once a page was put in or a
// list written anew: an entry with another number than its heading, one that gives a page its heading is not on, one
// whose link opens another page or that lost its link, one of a page that was taken out, and two sections of one number.
// Nothing is said of what disagreed before, or of a file whose numbers start again.
import { cut, facesApart, marksOf, pagesNow, sectionsOf, some, type Entry, type Finding, type Heading, type Numbers, type PdfRead, type Sections } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

/** The share of the old file's entries that must agree with its pages for the two to be read as one thing. */
const AGREES = 0.9;
/** The fewest sections, or entries, that show how a file counts them. */
const RUN = 3;

const quoted = (t: string): string => `"${cut(t, 40)}"`;
const many = (n: number, one: string, more: string): string => (n === 1 ? one : more);
const idOf = (e: Entry): string => `${e.on === null ? "mark" : "line"} ${e.key}`;

interface Read {
  readonly sections: Sections;
  /** The number of a page by its place; in a file whose pages print none, as the old one's contents gave them. */
  readonly numbers: Numbers;
}
/** The page an entry should open: its heading's; else, where all that open theirs are one number of pages from the page they give, the one as far from its own. */
function due({ sections }: Read, e: Entry): number | null {
  if (e.of !== null || e.says === null) return e.of?.page ?? null;
  const right = sections.entries.filter((x) => x.on === e.on && x.says !== null && x.opens !== null && x.opens === x.of?.page);
  const [shift, ...others] = new Set(right.map((x) => (x.opens ?? 0) - (x.says ?? 0)));
  return shift === undefined || others.length > 0 || right.length < RUN ? null : e.says + shift;
}

/** What may be wrong with an entry: whether it can be told of one, and whether it is. */
interface Fault {
  readonly told: (e: Entry) => boolean;
  readonly wrong: (at: Read, e: Entry) => boolean;
}
const NUMBER: Fault = {
  told: (e) => e.of !== null && e.number !== "" && e.of.number !== "",
  wrong: (_, e) => e.number !== e.of?.number,
};
const PAGE: Fault = { told: (e) => e.of !== null && e.says !== null, wrong: ({ numbers }, e) => e.of !== null && ![null, e.says].includes(numbers.of(e.of.page)) };

/** The entries at fault now, where such entries of the old file were well: all but a few, and these among them. */
function newFaults(was: Read, now: Read, { told, wrong }: Fault): Entry[] {
  const olds = was.sections.entries.filter(told);
  const bad = new Set(olds.filter((e) => wrong(was, e)).map(idOf));
  if (olds.length < RUN || bad.size > (1 - AGREES) * olds.length) return [];
  return now.sections.entries.filter((e) => told(e) && wrong(now, e) && !bad.has(idOf(e)));
}

/** The entries of the contents that have no link where all of the old file's had, and the others have. */
function unlinked(was: Sections, now: Sections): Entry[] {
  const lines = (s: Sections): Entry[] => s.entries.filter((e) => e.on !== null && e.of !== null);
  const [olds, all] = [lines(was), lines(now)];
  const bare = all.filter((e) => e.opens === null);
  return olds.length >= RUN && olds.every((e) => e.opens !== null) && 2 * bare.length < all.length ? bare : [];
}

/** Whether a page prints the words of a heading, its number before them where `numbered`. */
type Prints = (page: number, h: Heading, numbered: boolean) => boolean;
const letters = (t: string): string => t.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, "");
function printsOf({ model }: PdfRead): Prints {
  const pages = model.pages.map((p) => letters(p.lines.map((l) => l.text).join("")));
  return (page, h, numbered) => pages[page]?.includes(letters(numbered ? h.text : h.key)) === true;
}

/**
 * The entries now, but one that names a line read as a heading only since, whose words stood on that page before, while
 * they still stand on the page the entry was right about and leads to: which of the two is the heading is the reading's change.
 */
function steady(was: PdfRead, now: PdfRead, old: Sections, own: Sections): Sections {
  const pairs = [...pagesNow(was.model, now.model).to].map(([a, b]) => [was.model.pages.indexOf(a), now.model.pages.indexOf(b)] as const);
  const [to, from] = [new Map(pairs), new Map(pairs.map(([a, b]) => [b, a] as const))];
  const [had, has] = [printsOf(was), printsOf(now)];
  const before = new Map(old.entries.map((e) => [idOf(e), e] as const));
  const entries = own.entries.map((e): Entry => {
    const one = before.get(idOf(e));
    const [home, stood] = [to.get(one?.of?.page ?? one?.opens ?? -1), from.get(e.of?.page ?? -1)];
    if (one === undefined || e.of === null || home === undefined || stood === undefined || home === e.of.page || (e.opens !== home && (e.says === null || own.numbers.of(home) !== e.says))) return e;
    return had(stood, e.of, false) && has(home, e.of, false) ? { ...e, of: one.of === null ? null : { ...one.of, page: home } } : e;
  });
  return { ...own, entries };
}

/** Two sections side by side, headed in one face, that have one number, in a file that counted its sections on. */
function twice(was: Sections, now: Sections, stood: (h: Heading) => boolean): [Heading, Heading][] {
  const at = (s: Sections, d: number): Heading[] => s.headings.filter((h) => h.number !== "" && h.number.split(".").length === d);
  return [1, 2, 3].flatMap((d) => {
    const old = at(was, d).map((h) => h.number);
    const counts = d > 1 || old.every((n, k) => k === 0 || Number(n) === Number(old[k - 1]) + 1);
    if (old.length < RUN || new Set(old).size < old.length || !counts) return [];
    const two = at(now, d).flatMap((h, k, all): [Heading, Heading][] => {
      const before = all[k - 1];
      return before !== undefined && before.number === h.number && before.key !== h.key && !facesApart(before.font, h.font) && !(stood(before) && stood(h)) ? [[before, h]] : [];
    });
    // Where half of the sections and more stand twice, each has its like beside it, as in another language, under one number.
    return 2 * two.length >= old.length ? [] : two;
  });
}

const line = (kind: string, on: number | null, es: readonly Pick<Entry, "key">[], seen: string, fix: string): Finding => ({
  key: `${kind} ${on ?? "marks"} ${es.map((e) => e.key).join("|")}`,
  at: on === null ? "the bookmarks" : `page ${on + 1}`,
  seen: `${on === null ? "they" : "the contents"} ${seen}`,
  fix,
  rank: 1,
});

function numbersApart(on: number | null, es: readonly Entry[], was: Sections, pairs: readonly [Heading, Heading][]): Finding {
  const old = new Map(was.headings.map((h) => [h.key, h.number] as const));
  const of = es.flatMap((e) => e.of ?? []);
  const two = [...new Set(pairs.filter((p) => p.some((h) => of.includes(h))).map(([h]) => h.number))];
  const so = two.length === 0 ? "" : `, so two sections are ${some(two)}`;
  return line(
    "numbers apart",
    on,
    es,
    `say ${some(es.map((e) => quoted(`${e.number}. ${e.words}`)))}, where the ${many(es.length, "heading reads", "headings read")} ${some(of.map((h) => `${quoted(h.text)} (page ${h.page + 1})`))}${so}`,
    es.every((e) => old.get(e.key) === e.of?.number)
      ? `Write the new ${many(es.length, "number at the heading", "numbers at the headings")} too`
      : `Give each entry the number of its heading`,
  );
}

const pagesApart = (on: number | null, es: readonly Entry[], numbers: Numbers): Finding =>
  line(
    "pages apart",
    on,
    es,
    `have ${some(es.map((e) => `${quoted(e.words)} on page ${e.says ?? 0}, not ${numbers.of(e.of?.page ?? 0)}`))}`,
    `Write the ${many(es.length, "page its heading stands", "pages their headings stand")} on now`,
  );

/** Entries that open another page than theirs, and those that open none. `page`: where each should lead. */
function linksApart(on: number | null, es: readonly Entry[], page: (e: Entry) => number): Finding {
  const [astray, bare] = [es.filter((e) => e.opens !== null), es.filter((e) => e.opens === null)];
  const seen = [
    ...(astray.length === 0 ? [] : [`open the wrong page at ${some(astray.map((e) => `${quoted(e.words)} (page ${(e.opens ?? 0) + 1} of the file, not ${page(e) + 1})`))}`]),
    ...(bare.length === 0 ? [] : [`have no link at ${some(bare.map((e) => `${quoted(e.words)} (page ${page(e) + 1} of the file)`))}, where the other entries have one`]),
  ];
  const fix = on === null ? "Let each bookmark open the page its heading is on" : "Set a link over each entry, without a frame (/Border [0 0 0]), to the page its heading is on";
  return line("links apart", on, es, seen.join(", and "), fix);
}

/** The share of a file's pages from which on what stays is a part of it handed on, with its contents as they were. */
const A_PART = 1 / 3;
const isPart = (was: PdfRead, to: ReadonlyMap<unknown, unknown>): boolean => was.model.pages.length - to.size >= A_PART * was.model.pages.length;
/** The lines of each page, their letters alone. */
const linesOf = ({ model }: PdfRead): ReadonlySet<string>[] => model.pages.map((p) => new Set(p.lines.map((l) => letters(l.text))));

/** The entries of the contents, one of a name, whose heading went with its page: no line of another page reads as it did. */
function takenOut(was: PdfRead, now: PdfRead, old: Sections, own: Sections): Entry[] {
  const { to } = pagesNow(was.model, now.model);
  if (isPart(was, to)) return [];
  const went = new Map(old.entries.flatMap((e) => {
    const page = e.of === null ? undefined : was.model.pages[e.of.page];
    return e.on === null || e.of === null || page === undefined || to.has(page) ? [] : [[e.key, e.of] as const];
  }));
  const lines = linesOf(now);
  return own.entries.filter((e, k, all) => {
    const h = went.get(e.key);
    return all.findIndex((x) => x.on === e.on && x.key === e.key) === k && e.on !== null && e.of === null && h !== undefined && !lines.some((ls, page) => page !== e.on && (ls.has(letters(h.text)) || ls.has(letters(h.key))));
  });
}

/** What parts the entries of contents that run on in one paragraph, "The boats, 5 · The orchard, 6". */
const BETWEEN = /\s*[·•|;]\s*/u;
const RUN_IN = /^(.*\p{L}.*?)[,.: ]*\s(?:p\.? ?|page )?(\d{1,3})\.?$/iu;
interface Item {
  /** Its words, and those from each of its lines on: over the first entry stands a heading, or a text. */
  readonly words: readonly string[];
  readonly says: number;
}
/** Lines that one entry runs over at most. */
const OVER = 3;
/** An entry in the text between two marks, up to the first of its lines that ends in a page's number: after the last entry another text begins, and before the first one ends. */
function itemOf(text: string, k: number): Item | null {
  const all = text.split("\n");
  const lines = k === 0 ? all.slice(-OVER) : all.slice(0, OVER);
  for (const [to] of lines.entries()) {
    const found = lines.slice(0, to + 1).flatMap((_, from) => RUN_IN.exec(lines.slice(from, to + 1).join(" ").trim()) ?? []);
    if (found.length > 0) return { words: found.filter((_, n) => n % 3 === 1), says: Number(found[2]) };
  }
  return null;
}
/** The entries of such a paragraph of a page, the longest run of them whose numbers rise. */
function runInOf(lines: readonly string[]): Item[] {
  const texts = lines.join("\n").split(BETWEEN);
  if (texts.length < RUN) return [];
  const runs: Item[][] = [[]];
  for (const item of texts.map(itemOf)) {
    const run = runs.at(-1) ?? [];
    if (item !== null && item.says > (run.at(-1)?.says ?? 0)) run.push(item);
    else runs.push(item === null ? [] : [item]);
  }
  return runs.reduce((a, b) => (b.length > a.length ? b : a), []);
}
/** The entries of a paragraph of contents whose pages were taken out, by the words that headed them. */
function runInOut(was: PdfRead, now: PdfRead): Finding[] {
  const { to } = pagesNow(was.model, now.model);
  if (to.size === was.model.pages.length || isPart(was, to)) return [];
  const [olds, news] = [linesOf(was), linesOf(now)];
  const went = was.model.pages.flatMap((p, k) => (to.has(p) ? [] : [olds[k] ?? new Set<string>()]));
  return now.model.pages.flatMap((p, on) => {
    const items = runInOf(p.lines.map((l) => l.text));
    const out = items.length < RUN ? [] : items.flatMap((e) => {
      const words = e.words.find((w) => went.some((ls) => ls.has(letters(w))));
      return words === undefined || news.some((ls, k) => k !== on && ls.has(letters(words))) ? [] : [{ key: letters(words), words, says: e.says }];
    });
    return out.length === 0 || 2 * out.length > items.length ? [] : [stillListed(on, out, "entry", "entries")];
  });
}

const stillListed = (on: number | null, es: readonly Pick<Entry, "key" | "words" | "says">[], one = "line", more = "lines"): Finding =>
  line(
    "still listed",
    on,
    es,
    `still list ${some(es.map((e) => `${quoted(e.words)}${e.says === null ? "" : ` on page ${e.says}`}`))}, and ${many(es.length, "that page is", "those pages are")} not in the file any more`,
    `Take ${many(es.length, `that ${one}`, `those ${more}`)} out of the contents, or tell the person that ${many(es.length, "it stands", "they stand")} there`,
  );

/** The bookmarks that opened a page which is not in the file any more, and open none now, as PyMuPDF's `delete_page` leaves them. */
function leftBehind(was: PdfRead, now: PdfRead): Finding[] {
  const { to } = pagesNow(was.model, now.model);
  const went = new Set(was.model.pages.filter((p) => !to.has(p)).map((p) => p.key));
  if (went.size === 0) return [];
  const [had, has] = [marksOf(was), marksOf(now)];
  const dead = [...new Set(has.filter((m) => m.page === null && had.some((o) => o.title === m.title && o.page !== null && went.has(o.page)) && !had.some((o) => o.title === m.title && o.page === null)).map((m) => m.title))];
  if (dead.length === 0) return [];
  return [{
    key: `dead marks ${dead.join("|")}`,
    at: "the bookmarks",
    seen: `${some(dead.map(quoted))} ${many(dead.length, "opens", "open")} no page any more, as ${many(dead.length, "its page is", "their pages are")} not in the file`,
    fix: `Take ${many(dead.length, "it", "them")} out (PyMuPDF: \`doc.set_toc([t for t in doc.get_toc(False) if t[2] > 0])\`)`,
    rank: 1,
  }];
}

/** The faults list by list; the bookmarks' only where the contents have not the same. */
function byList(es: readonly Entry[]): [number | null, Entry[]][] {
  const printed = new Set(es.filter((e) => e.on !== null).map((e) => e.key));
  return [...Map.groupBy(es.filter((e) => e.on !== null || !printed.has(e.key)), (e) => e.on)];
}

export function contentsApart({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const old = sectionsOf(was);
  const own = steady(was, now, old, sectionsOf(now));
  const had = printsOf(was);
  const before: Read = { sections: old, numbers: old.numbers };
  // Contents that give each heading's page by its place in the file are right in one that prints no numbers, whatever they gave before.
  const byPlace = own.entries.every((e) => e.says === null || e.of === null || e.says === e.of.page + 1);
  const after: Read = { sections: own, numbers: own.numbers.printed || byPlace ? own.numbers : old.numbers };
  const LINK: Fault = {
    told: (e) => e.opens !== null,
    wrong: (at, e) => {
      const to = due(at, e);
      return to !== null && to !== e.opens;
    },
  };
  // Two that both stood there before are one heading and a step of a list, read as two only since.
  const pairs = twice(old, own, (h) => was.model.pages.some((_, k) => had(k, h, true)));
  const numbers = newFaults(before, after, NUMBER);
  const said = new Set(numbers.map((e) => e.of));
  return [
    ...byList(numbers).map(([on, es]) => numbersApart(on, es, old, pairs)),
    ...byList(newFaults(before, after, PAGE)).map(([on, es]) => pagesApart(on, es, after.numbers)),
    ...byList(takenOut(was, now, old, own)).map(([on, es]) => stillListed(on, es)),
    ...runInOut(was, now),
    ...leftBehind(was, now),
    ...byList([...newFaults(before, after, LINK), ...unlinked(old, own)]).map(([on, es]) => linksApart(on, es, (e) => due(after, e) ?? 0)),
    ...pairs.flatMap(([a, b]): Finding[] =>
      said.has(a) || said.has(b)
        ? []
        : [
            {
              key: `two sections ${a.number} ${a.key} ${b.key}`,
              at: `page ${b.page + 1}`,
              seen: `the heading ${quoted(b.text)} has the number of ${quoted(a.text)}${a.page === b.page ? "" : ` on page ${a.page + 1}`}, where no two sections had one number before`,
              fix: "Number the sections on from there, in the contents and wherever the text names them too",
              rank: 1,
            },
          ],
    ),
  ];
}
