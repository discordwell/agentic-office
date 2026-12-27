// How a PDF's page is set, to compare a page put into a finished file with those beside it: where its text starts, its
// heading, the look of its text, the lines that run in its margins and the rules drawn there. What the pages beside do
// not agree on is no measure.
import type { ObjRef } from "@agentic-office/types";
import { partsOf } from "../../core/pdf/running/lines.ts";
import { displaySize, type PageModel, type TextBlock, type TextLine, type TextSpan } from "../../core/pdf/read/index.ts";
import { facesOf, isSetAnew, type Faces } from "./pdf-put-in.ts";
import { pagesNow, wordsOn, type PdfRead } from "./pdf-things.ts";
import { bagOf, similarity } from "../../core/compare/align.ts";

export interface HeadSet {
  readonly text: string;
  readonly size: number;
  readonly colour: string;
  readonly bold: boolean;
  /** Its baseline from the top of the page. */
  readonly down: number;
}
/** Words that run in a margin, or a rule drawn there. */
export interface Margin {
  readonly row: "top" | "bottom";
  /** Its words, the figures in them as "#"; "" for a rule. */
  readonly words: string;
  readonly text: string;
  /** From the page's edge on its side. */
  readonly off: number;
  readonly x0: number;
  readonly x1: number;
  readonly size: number;
}
export interface PageSet {
  readonly page: PageModel;
  readonly wide: number;
  readonly high: number;
  /** Where its text starts, from the left edge of the paper, and how many lines start there. */
  readonly edge: number;
  readonly onEdge: number;
  readonly head: HeadSet | null;
  /** The look most letters of its text have. */
  readonly size: number;
  readonly colour: string;
  readonly font: string;
  /** The words that run in its margins as on other pages, and the rules there. */
  readonly margins: readonly Margin[];
}

const RUNNING: ReadonlySet<string> = new Set(["header", "footer", "page_number"]);
const TEXT: ReadonlySet<string> = new Set(["paragraph", "list_item", "other"]);
/** The fewest lines of text, and letters, that show how a page is set. */
const SHOWS = { lines: 3, letters: 80 };
/** The share of a page's height at its top and foot where a line runs, or a rule stands. */
const MARGIN = 0.14;
/** Words this short, that the reader finds in the margins of this many of the old pages, run there. */
const RUNS = { pages: 2, letters: 70 };

const blank = (text: string): string => text.toLowerCase().replace(/\d+/gu, "#").replace(/\s+/gu, " ").trim();
const letters = (s: TextSpan): number => s.text.replace(/\s/gu, "").length;

function most<T>(spans: readonly TextSpan[], of: (s: TextSpan) => T): T | undefined {
  const count = new Map<T, number>();
  for (const s of spans) count.set(of(s), (count.get(of(s)) ?? 0) + letters(s));
  return [...count].sort((a, b) => b[1] - a[1])[0]?.[0];
}

/** The words and rules in a page's margins, whether they run on other pages or not. */
export function marginsOf(page: PageModel): Margin[] {
  const { w: wide, h: high } = displaySize(page);
  const row = (y: number): Margin["row"] | null => (y < MARGIN * high ? "top" : y > (1 - MARGIN) * high ? "bottom" : null);
  const seen = page.lines.filter((l) => l.dir === 0 && !l.invisible);
  const words = seen.flatMap((l) => {
    const at = row(l.base);
    const size = Math.max(...l.spans.map((s) => s.size));
    return at === null ? [] : partsOf(l).map((p) => ({ row: at, words: blank(p.text), text: p.text, off: at === "top" ? l.base : high - l.base, x0: p.x0, x1: p.x1, size }));
  });
  const rules = page.rules.flatMap((r) => {
    const at = row(r.top);
    return at === null || r.x1 - r.x0 < 0.2 * wide ? [] : [{ row: at, words: "", text: "", off: at === "top" ? r.top : high - r.top, x0: r.x0, x1: r.x1, size: 0 }];
  });
  return [...words, ...rules];
}

/** The words of a page's headers and footers, as the reader finds them. */
const runningOn = (page: PageModel | undefined): Set<string> =>
  new Set((page?.blocks ?? []).filter((b) => RUNNING.has(b.kind)).flatMap((b) => b.lines.flatMap((k) => page?.lines[k] ?? []).flatMap((l) => partsOf(l).map((p) => blank(p.text)))));

/** How a page is set; null for one of few words, or a scan. `runs`: the words that run in the file's margins. */
function setOf(page: PageModel, runs: ReadonlySet<string>, faces: Faces): PageSet | null {
  const { w: wide, h: high } = displaySize(page);
  const margins = marginsOf(page).filter((m) => m.words === "" || runs.has(m.words));
  const running = (l: TextLine): boolean => partsOf(l).every((p) => margins.some((m) => m.words === blank(p.text) && Math.abs((m.row === "top" ? m.off : high - m.off) - l.base) < 1));
  const linesOf = (b: TextBlock): TextLine[] => b.lines.flatMap((k) => page.lines[k] ?? []).filter((l) => l.dir === 0 && l.aslant !== true && !l.invisible && l.text.trim() !== "" && !running(l));
  const own = page.blocks.filter((b) => !RUNNING.has(b.kind) && linesOf(b).length > 0).toSorted((a, b) => a.rect.top - b.rect.top);
  const [first] = own;
  const text = own.filter((b) => TEXT.has(b.kind)).flatMap(linesOf);
  const spans = text.flatMap((l) => l.spans);
  if (page.text !== "real" || text.length < SHOWS.lines || spans.reduce((n, s) => n + letters(s), 0) < SHOWS.letters) return null;
  const all = [...text, ...own.filter((b) => b.kind === "heading").flatMap(linesOf)];
  const edge = Math.min(...all.map((l) => l.rect.x0));
  const lead = first?.kind === "heading" ? linesOf(first)[0] : undefined;
  const span = lead?.spans[0];
  return {
    page,
    wide,
    high,
    edge,
    onEdge: all.filter((l) => l.rect.x0 - edge < 1.5).length,
    head: lead === undefined || span === undefined ? null : { text: first?.text.trim() ?? "", size: span.size, colour: span.color, bold: span.bold || faces(span.font).bold, down: lead.base },
    size: most(spans, (s) => Math.round(s.size * 10) / 10) ?? 0,
    colour: most(spans, (s) => s.color) ?? "#000000",
    font: faces(most(spans, (s) => s.font) as ObjRef | null).name,
    margins,
  };
}

export interface NewPage {
  /** Its place in the file, from 0. */
  readonly at: number;
  readonly set: PageSet;
  /** The old pages next to it that are set as it might be, the nearest first. */
  readonly beside: readonly PageSet[];
}

/** Pages this unlike the ones they stand in place of are new. */
const OTHER = 0.3;
/** How many pages on each side of a new one it is compared with. */
const NEAR = 3;

/** The first line of a page's own text; "" for a short one, which many pages may open with. */
function opensWith(page: PageModel, runs: ReadonlySet<string>): string {
  const [first] = page.lines.filter((l) => l.dir === 0 && !l.invisible && !partsOf(l).every((p) => p.text.trim() === "" || runs.has(blank(p.text)))).toSorted((a, b) => a.base - b.base);
  const words = first?.text.replace(/\s+/gu, " ").trim() ?? "";
  return words.length < OPENS ? "" : words;
}
const OPENS = 20;

/** The pages put into a file, each with the old ones beside it on the same paper. */
export function newPages(was: PdfRead, now: PdfRead): NewPage[] {
  const { pages } = now.model;
  if (isSetAnew(was, now)) return [];
  const pairs = [...pagesNow(was.model, now.model).to].filter(([a, b]) => similarity(bagOf(wordsOn(a)), bagOf(wordsOn(b))) >= OTHER);
  const kept = new Set(pairs.map(([, b]) => pages.indexOf(b)));
  if (kept.size === pages.length || kept.size < 2) return [];
  const count = new Map<string, number>();
  for (const k of kept) for (const w of runningOn(pages[k])) count.set(w, (count.get(w) ?? 0) + 1);
  const runs = new Set([...count].flatMap(([w, n]) => (n >= RUNS.pages && w.length <= RUNS.letters ? [w] : [])));
  const faces = facesOf(now.doc);
  const sets = pages.map((p) => setOf(p, runs, faces));
  // An old page with more on it now is no new one.
  const paired = new Set(pairs.map(([a]) => a));
  const grown = new Set(was.model.pages.filter((p) => !paired.has(p)).map((p) => opensWith(p, runs)).filter((w) => w !== ""));
  return sets.flatMap((set, at): NewPage[] => {
    if (kept.has(at) || set === null || grown.has(opensWith(set.page, runs))) return [];
    const like = (k: number): PageSet[] => {
      const s = kept.has(k) ? sets[k] : null;
      return s == null || Math.abs(s.wide - set.wide) > 3 || Math.abs(s.high - set.high) > 3 ? [] : [s];
    };
    const beside = pages.flatMap((_, k) => like(k).map((s) => ({ s, far: Math.abs(k - at) + (k > at ? 0.5 : 0), after: k > at })));
    const near = [true, false].flatMap((after) => beside.filter((x) => x.after === after).toSorted((a, b) => a.far - b.far).slice(0, NEAR));
    return near.length < 2 ? [] : [{ at, set, beside: near.toSorted((a, b) => a.far - b.far).map((x) => x.s) }];
  });
}
