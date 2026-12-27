// The sections of a PDF as its pages head them, and as its lists name them: a contents page's entries, each with the
// page it gives and the one its link opens, and the bookmarks. A list is one where its entries' words head other pages.
import { displaySize, type PageModel, type PdfModel, type TextLine } from "../../core/pdf/read/index.ts";
import { facesOf, type Faces } from "./pdf-put-in.ts";
import { linksOf, marksOf, type PdfRead } from "./pdf-things.ts";

/** Words that start with a section's number, or not. */
interface Titled {
  /** "5" or "2.3"; "" for none. */
  readonly number: string;
  /** The words after it, as they stand and as they compare. */
  readonly words: string;
  readonly key: string;
}
export interface Heading extends Titled {
  /** Its page's place in the file, from 0. */
  readonly page: number;
  /** As it stands, its number with it. */
  readonly text: string;
  readonly font: string;
}
export interface Entry extends Titled {
  /** The page of the contents it stands on, from 0; null for a bookmark. */
  readonly on: number | null;
  /** The page number it gives; null for none. */
  readonly says: number | null;
  /** The page it opens, from 0; null for none. */
  readonly opens: number | null;
  /** The heading it names; null where none has its words, or several have. */
  readonly of: Heading | null;
}
export interface Sections {
  readonly headings: readonly Heading[];
  /** Those of the lists, whose words mostly head other pages. */
  readonly entries: readonly Entry[];
  /** How far a page's own number is from its place, from 0: as the pages print it, else as the contents give them all. */
  readonly numbers: Numbers;
}
export interface Numbers {
  /** null where the page prints none and the ones before and after it are not counted as one. */
  readonly of: (page: number) => number | null;
  /** Whether the pages print them, or a viewer shows them. */
  readonly printed: boolean;
}

const LEAD = /^\(?(?:(?:chapter|section|part|kapitel|abschnitt|chapitre|capítulo|sección)\s+)?(\d{1,3}(?:\.\d{1,3})*)[.):]*\s+(?=\S)/iu;
/** What leads from an entry's words to its page. */
const LEADER = new Set(" \t\u00a0.…·_");
/** The words of a contents line, and the page it gives after its dots or its gap; null for none. */
function entryOf(text: string): { readonly words: string; readonly says: number | null } {
  const [figure = ""] = /\d{1,4}$/u.exec(text) ?? [];
  let end = text.length - figure.length;
  while (end > 0 && LEADER.has(text[end - 1] ?? "")) end--;
  const words = text.slice(0, end);
  const gives = figure !== "" && end < text.length - figure.length && /\p{L}/u.test(words);
  return gives ? { words, says: Number(figure) } : { words: text, says: null };
}

export function titled(text: string): Titled {
  const [lead = "", number = ""] = LEAD.exec(text) ?? [];
  const words = text.slice(lead.length).trim();
  return { number, words, key: words.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim() };
}

const RUNNING: ReadonlySet<string> = new Set(["header", "footer", "page_number"]);
/** The share of a page's height at its top and foot where its number runs, and the most letters of the line it is in. */
const [MARGIN, RUNS] = [0.13, 90];
/** The share of a file's pages, and the fewest of them, that must count alike for their figures to be page numbers. */
const [ALIKE, FEWEST] = [0.1, 2];
/** The fewest entries of a list, each the words of a heading elsewhere. */
const LIST = 3;

const headingsOn = (p: PageModel, page: number, faces: Faces): Heading[] => {
  // The words of a contents line, whose page stands at the other end of it.
  const listed = new Set(rowsOf(p).flatMap(({ text }) => ((e) => (e.says === null ? [] : [titled(e.words).key]))(entryOf(text))));
  return p.blocks.flatMap((b) => {
    const text = b.text.replace(/\s+/gu, " ").trim();
    const t = titled(text);
    return b.kind === "heading" && /\p{L}/u.test(t.key) && !listed.has(t.key) ? [{ ...t, page, text, font: faces(p.lines[b.lines[0] ?? -1]?.spans[0]?.font ?? null).name }] : [];
  });
};

/** A page's lines as they are read across, those at one height as one. */
function rowsOf(p: PageModel): { readonly text: string; readonly base: number }[] {
  const running = new Set(p.blocks.filter((b) => RUNNING.has(b.kind)).flatMap((b) => b.lines));
  const lines = p.lines.filter((l, k) => !running.has(k) && l.dir === 0 && !l.invisible && l.text.trim() !== "");
  const rows: TextLine[][] = [];
  for (const l of lines.toSorted((a, b) => a.base - b.base)) {
    const row = rows.at(-1);
    if (row?.[0] !== undefined && l.base - row[0].base < 2) row.push(l);
    else rows.push([l]);
  }
  return rows.map((row) => ({ base: row[0]?.base ?? 0, text: row.toSorted((a, b) => a.rect.x0 - b.rect.x0).map((l) => l.text.trim()).join(" ") }));
}

/** How far the number each page prints in its margins is from its place: the one figure there, a heading's own left out, that other pages have as far off; none where there are two such. */
function printedOff(model: PdfModel): Map<number, number> {
  const figures = model.pages.map((p, k) => {
    const { h } = displaySize(p);
    const headed = new Set(p.blocks.filter((b) => b.kind === "heading").flatMap((b) => b.lines));
    const running = p.lines.filter((l, n) => !headed.has(n) && !l.invisible && l.text.length <= RUNS && (l.base < MARGIN * h || l.base > (1 - MARGIN) * h));
    return new Set([...running, ...p.stamps].flatMap((l) => (l.text.match(/(?<![\d.,/-])\d{1,4}(?![\d,/-]|\.\d)/gu) ?? []).map((n) => Number(n) - k)));
  });
  const count = new Map<number, number>();
  for (const offs of figures) for (const o of offs) count.set(o, (count.get(o) ?? 0) + 1);
  const enough = Math.max(FEWEST, ALIKE * model.pages.length);
  return new Map(
    figures.flatMap((offs, k): [number, number][] => {
      const [only, ...others] = [...offs].filter((o) => (count.get(o) ?? 0) >= enough);
      return only === undefined || others.length > 0 ? [] : [[k, only]];
    }),
  );
}

/** The number each page prints, or a viewer shows; those that print none count on from the ones beside them. */
function numbersOf(model: PdfModel, entries: readonly Entry[]): Numbers {
  const off = printedOff(model);
  if (off.size > 0) {
    const known = [...off.keys()].toSorted((a, b) => a - b);
    const of = (k: number): number | null => {
      const [before, after] = [known.findLast((n) => n <= k), known.find((n) => n >= k)].map((n) => (n === undefined ? null : (off.get(n) ?? null)));
      return before != null && before === after ? k + before : null;
    };
    return { of, printed: true };
  }
  const labels = model.pages.map((p) => (/^\d+$/u.test(p.label ?? "") ? Number(p.label) : null));
  if (labels.some((l) => l !== null)) return { of: (k) => labels[k] ?? null, printed: true };
  const given = new Set(entries.flatMap((e) => (e.says === null || e.of === null ? [] : [e.says - e.of.page])));
  const [shift = 1] = given.size === 1 ? given : [1];
  return { of: (k) => k + shift, printed: false };
}

type Named = Omit<Entry, "of">;

/** The lines of each page that may be entries of a contents list: words with a page's number after them, or a link. */
function named(read: PdfRead): Named[] {
  const links = linksOf(read);
  return read.model.pages.flatMap((p, on) => {
    const from = links.filter((l) => l.on === p && l.to !== null && l.box !== null);
    return rowsOf(p).flatMap(({ text, base }): Named[] => {
      const link = from.find((l) => l.box !== null && base > l.box.top - 1 && base < l.box.bottom + 1);
      const { words, says } = entryOf(text);
      if (says === null && link === undefined) return [];
      const opens = link?.to == null ? null : read.model.pages.indexOf(link.to);
      return [{ ...titled(words), on, says, opens }];
    });
  });
}

function marks(read: PdfRead): Named[] {
  const at = new Map(read.model.pages.map((p, k) => [p.key, k] as const));
  return marksOf(read).map(({ title, page }) => ({ ...titled(title.replace(/\s+/gu, " ")), on: null, says: null, opens: page === null ? null : (at.get(page) ?? null) }));
}

export function sectionsOf(read: PdfRead): Sections {
  const { model } = read;
  const faces = facesOf(read.doc);
  const headings = model.pages.flatMap((p, k) => headingsOn(p, k, faces));
  const by = Map.groupBy(headings, (h) => h.key);
  /** The heading an entry names: the only one of its words on another page, or of several the one of its number too. */
  const of = (e: Named): Heading | null => {
    const all = (by.get(e.key) ?? []).filter((h) => h.page !== e.on);
    if (all.length === 1) return all[0] ?? null;
    const same = all.filter((h) => h.number === e.number);
    return same.length === 1 ? (same[0] ?? null) : null;
  };
  const all = [...named(read), ...marks(read)].map((e): Entry => ({ ...e, of: of(e) }));
  const lists = Map.groupBy(all, (e) => e.on);
  const entries = all.filter((e) => {
    const list = lists.get(e.on) ?? [];
    const known = list.filter((x) => x.of !== null).length;
    return known >= LIST && 2 * known >= list.length;
  });
  return { headings, entries, numbers: numbersOf(model, entries) };
}
