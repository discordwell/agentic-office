// The running heads and feet of a PDF's pages, which the Word file's body leaves out. A piece of a page's head or foot,
// its words set apart from others on their line by a wide gap, runs where the same words stand at one height on page
// after page, or where it is a page number that counts the pages (page-number.ts). A line the file marks as a page's
// furniture (its stamps) runs whatever it says. Everything else stays in the body: lines alike but for their digits
// ("Invoice 1041", "Invoice 1048"), a chapter's heading at the top of its page, and a head with a line of the body
// above it.
import type { PageModel, PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import { numberForm, type NumberForm } from "./page-number.ts";
import { charXs, type Drawn } from "./text.ts";

/** "edge": down a side of the page, set a quarter turn from its text, as a form's number is. */
export type Side = "head" | "foot" | "edge";

/** Words of a page's head or foot, set apart by a wide gap from any others on their line, or a turned line at its edge. */
export interface Piece {
  readonly side: Side;
  /** From 1. */
  readonly page: number;
  readonly text: string;
  readonly x0: number;
  readonly x1: number;
  readonly size: number;
  /** Its baseline's distance from the page's top, for a head, or its foot; a turned line's from the page's left. */
  readonly off: number;
  /** The page's line it is of; null for one of a line the file marks as furniture, which the page's lines leave out. */
  readonly line: TextLine | null;
  readonly number: NumberForm | null;
  /** What it is drawn in. */
  readonly drawn: Drawn;
}

/** The pieces that are one running head or foot: the same words, or one form of page number, on each of its pages. */
export interface RunningPart {
  readonly side: Side;
  readonly pieces: readonly Piece[];
  /** For numbers that count the pages: how far most are ahead of their page's place in the file; null for words. */
  readonly counts: { readonly from: number } | null;
}

export interface Running {
  /** The lines the body leaves out. */
  readonly lines: ReadonlySet<TextLine>;
  readonly parts: readonly RunningPart[];
}

/** The share of a page's height at its top and at its foot where running heads and feet stand (inferred). */
const ZONE = 0.15;
/** A running head stands at one height on every page, within this many points. */
const LEVEL = 3;
/** Pieces of a line this share of the page's width apart or more are no label and its value (inferred). */
const FAR = 0.2;
/** Lines this many times their type size apart or less may be one text's (inferred). */
const CLOSE = 3.5;
/** A first page's own head stands this many times its type size or more from the page's text (inferred). */
const APART = 2;
/** Type no larger than this share of the body's is small print (inferred). */
const SMALL = 0.92;
/** Type this much larger than the body's is a heading's. */
const LARGE = 1.15;

const plain = (s: string): string => s.normalize("NFKC").replace(/\s+/gu, " ").trim();

/** A line's words where wide gaps part it. */
export function partsOf(line: TextLine): { text: string; x0: number; x1: number }[] {
  const out: { text: string; x0: number; x1: number }[] = [];
  const xs = charXs(line);
  const wide = 0.8 * (line.spans[0]?.size ?? 10);
  [...line.text].forEach((ch, k) => {
    const x = xs[k];
    const last = out.at(-1);
    if (x === null || x === undefined || /\s/u.test(ch)) {
      if (last !== undefined) out[out.length - 1] = { ...last, text: `${last.text}${ch}` };
    } else if (last === undefined || x[0] - last.x1 > wide) out.push({ text: ch, x0: x[0], x1: x[1] });
    else out[out.length - 1] = { text: last.text + ch, x0: last.x0, x1: x[1] };
  });
  return out;
}

/** What the words of a line are drawn in at `x`. */
const drawnAt = (line: TextLine, x: number): Drawn =>
  line.spans.findLast((s) => s.rect.x0 <= x + 0.5) ?? line.spans[0] ?? { font: null, size: 10, bold: false, color: "#000000" };

/** The pieces at a page's head and foot: its lines' there, a table's left out, and those of its marked furniture. */
function piecesOf(page: PageModel, n: number, tables: ReadonlySet<string>): Piece[] {
  const { w, h } = displaySize(page);
  const inTable = new Set(page.blocks.flatMap((b) => (b.kind === "table" ? b.lines : [])));
  const piece = (
    p: { text: string; x0: number; x1: number },
    at: { side: Side; base: number; line: TextLine | null; drawn: Drawn },
  ): Piece => ({
    ...p,
    text: plain(p.text),
    page: n,
    side: at.side,
    size: at.drawn.size,
    drawn: at.drawn,
    off: at.side === "foot" ? h - at.base : at.base,
    line: at.line,
    number: numberForm(plain(p.text)),
  });
  const lines = page.lines.flatMap((line, i): Piece[] => {
    if (line.dir === 90 || line.dir === 270) {
      const outer = line.rect.x1 <= ZONE * w || line.rect.x0 >= (1 - ZONE) * w;
      const at = { side: "edge" as const, base: line.base, drawn: drawnAt(line, line.rect.x0), line };
      return outer && line.covered.length === 0 ? [piece({ text: line.text, x0: line.rect.x0, x1: line.rect.x1 }, at)] : [];
    }
    const side = line.rect.bottom <= ZONE * h ? "head" : line.rect.top >= (1 - ZONE) * h ? "foot" : null;
    if (side === null || line.dir !== 0 || inTable.has(i) || line.covered.length > 0) return [];
    if (tables.has(plain(line.text))) return [];
    return partsOf(line).map((p) => piece(p, { side, base: line.base, drawn: drawnAt(line, p.x0), line }));
  });
  const marked = page.stamps.flatMap((s) => {
    const side: Side = (s.rect.top + s.rect.bottom) / 2 < h / 2 ? "head" : "foot";
    return s.parts.map((p) => piece(p, { side, base: s.base, drawn: { ...s.drawn, size: s.size }, line: null }));
  });
  return [...lines, ...marked].filter((p) => p.text !== "");
}

/** Pieces of one side that stand at one height, their `words` alike. */
function groupsOf(pieces: readonly Piece[], words: (p: Piece) => string): Piece[][] {
  const by = new Map<string, Piece[]>();
  for (const p of pieces) {
    const key = `${p.side}|${words(p)}`;
    by.set(key, [...(by.get(key) ?? []), p]);
  }
  return [...by.values()].flatMap((all) => {
    const out: Piece[][] = [];
    for (const p of [...all].sort((a, b) => a.off - b.off)) {
      const last = out.at(-1);
      if (last !== undefined && p.off - (last.at(-1)?.off ?? 0) <= LEVEL) last.push(p);
      else out.push([p]);
    }
    return out;
  });
}

/** A page number's form: whatever words stand beside it, its own number aside. */
function formOf(p: Piece): string {
  const n = p.number;
  if (n === null) return p.text;
  return n.parted ? "#-#" : `${n.before}${n.roman ? "#r" : "#"}${n.after}`;
}

/** Whether pages make a run: half the file's or more, or three or more that are two in five from first to last. */
function covers(pages: ReadonlySet<number>, all: number): boolean {
  const span = Math.max(...pages) - Math.min(...pages) + 1;
  return pages.size >= 2 && (pages.size >= all / 2 || (pages.size >= 3 && pages.size >= 0.4 * span));
}

/** The number most pieces are ahead of their page's place by, and how many are. */
function ahead(pieces: readonly Piece[]): { from: number; pages: number } {
  const by = new Map<number, number>();
  for (const p of pieces) {
    const d = (p.number?.value ?? 0) - p.page;
    by.set(d, (by.get(d) ?? 0) + 1);
  }
  const [from = 0, pages = 0] = [...by].sort((a, b) => b[1] - a[1] || Math.abs(a[0]) - Math.abs(b[0]))[0] ?? [];
  return { from, pages };
}

interface Seen {
  /** How many pages have words. */
  readonly pages: number;
  /** The body's type size. */
  readonly body: number;
  /** Whether nothing else stands at a piece's height. */
  readonly alone: (p: Piece) => boolean;
}

/** Whether page numbers go on, "2-1", "2-2", "3-1": each one more than the last, or 1, and one more half the time. */
function goesOn(group: readonly Piece[]): boolean {
  const all = [...group].sort((a, b) => a.page - b.page).map((p) => p.number);
  const more = all.filter((n, k) => k > 0 && n?.before === all[k - 1]?.before && n?.value === (all[k - 1]?.value ?? 0) + 1);
  const again = all.filter((n, k) => k > 0 && n?.value === 1);
  return group.length >= 2 && more.length + again.length === group.length - 1 && more.length >= again.length;
}

/**
 * The pieces of a group of one form that count the pages: a word for a page and nothing else beside the number says so;
 * other words beside it, or none, need two pages or more whose numbers step with them. A lone number on one page is its
 * number where it is the page's place and stands alone. A number in a heading's type, or a year, is the body's.
 */
function counting(group: readonly Piece[], s: Seen): readonly Piece[] {
  const [first] = group;
  const n = first?.number;
  if (first === undefined || n === null || n === undefined) return [];
  if (n.parted) return goesOn(group) ? group : [];
  const beside = `${n.before.replace(/\p{L}+\.?\s*$/u, "")}${n.total?.after ?? n.after}`;
  if (n.worded && !/\p{L}/u.test(beside)) return group;
  if (!n.worded && (group.some((p) => (p.number?.value ?? 0) >= 1900) || first.size >= LARGE * s.body)) return [];
  if (!n.worded && goesOn(group) && covers(new Set(group.map((p) => p.page)), s.pages)) return group;
  const { from } = ahead(group);
  const stepping = group.filter((p) => (p.number?.value ?? 0) - p.page === from);
  if (stepping.length >= 2) return covers(new Set(stepping.map((p) => p.page)), s.pages) ? stepping : [];
  return !n.worded && !n.roman && group.length === 1 && from === 0 && s.alone(first) ? group : [];
}

/** The numbers of a few pages, as a book's first in roman, that go on page by page where others' `counted` stand. */
function besideCount(group: readonly Piece[], counted: readonly Piece[]): readonly Piece[] {
  const [first] = group;
  const { from, pages } = ahead(group);
  const span = Math.max(...group.map((p) => p.page)) - Math.min(...group.map((p) => p.page)) + 1;
  if (first === undefined || first.number?.roman !== true || pages !== group.length || span !== pages || pages < 2) return [];
  const same = counted.some((p) => p.side === first.side && Math.abs(p.off - first.off) <= LEVEL && Math.abs(p.size - first.size) <= 0.5);
  return same && first.page + from >= 1 ? group : [];
}

/** On how many of its pages a piece of the body stands beyond a group's, nearer the page's edge, or names it as a label's value. */
function blocked(group: readonly Piece[], staying: (p: Piece) => boolean, page: (p: Piece) => PageEdge): number {
  return group.filter((p) => {
    if (p.side === "edge") return false;
    const { pieces, width } = page(p);
    return pieces.some((o) => {
      if (o.side !== p.side || o === p || !staying(o)) return false;
      if (o.off < p.off - 0.5 * p.size) return true;
      const level = Math.abs(o.off - p.off) <= 0.5 * p.size;
      const gap = Math.max(o.x0 - p.x1, p.x0 - o.x1);
      return level && gap < FAR * width;
    });
  }).length;
}

/** Whether a line is drawn as a piece's words are. */
function likeIt(p: Piece, l: TextLine): boolean {
  const d = drawnAt(l, l.rect.x0);
  return d.font === p.drawn.font && d.bold === p.drawn.bold && d.color === p.drawn.color && Math.abs(d.size - p.size) <= 0.5;
}

/**
 * Whether a group's words are the body's though the pages repeat them: on most of its pages the line next to them,
 * towards the middle of the page, is drawn as they are, close by, and is one and the same from end to end too, and no
 * head row a table repeats (`heads`). The pages are copies of one another there, as the letters of a mailing are.
 */
function goesOnAlike(group: readonly Piece[], model: PdfModel, running: ReadonlySet<TextLine>, heads: ReadonlySet<string>): boolean {
  const next = group.flatMap((p) => {
    if (p.side === "edge") return [];
    const page = model.pages[p.page - 1];
    const h = page === undefined ? 0 : displaySize(page).h;
    const off = (l: TextLine): number => (p.side === "foot" ? h - l.base : l.base);
    const inner = (page?.lines ?? []).filter((l) => l.dir === 0 && l !== p.line && !running.has(l) && off(l) > p.off + 0.5 * p.size);
    const [near] = inner.sort((a, b) => off(a) - off(b) || a.rect.x0 - b.rect.x0);
    if (near === undefined || off(near) - p.off > CLOSE * p.size || !likeIt(p, near)) return [];
    // Two rows of a table have a cell or more in common.
    const level = inner.filter((l) => off(l) - off(near) <= 0.3 * p.size).sort((a, b) => a.rect.x0 - b.rect.x0);
    const text = plain(level.map((l) => l.text).join(" "));
    return heads.has(text) ? [] : [text];
  });
  const most = Math.max(0, ...next.map((k) => next.filter((o) => o === k).length));
  return most >= 2 && 2 * most > group.length;
}

/** Whether two pieces stand at one place, by where they start, end or have their middle, and are drawn alike. */
function samePlace(a: Piece, b: Piece): boolean {
  if (a.side !== b.side || Math.abs(a.off - b.off) > LEVEL || Math.abs(a.size - b.size) > 0.5) return false;
  if (a.drawn.font !== b.drawn.font || a.drawn.color !== b.drawn.color || a.drawn.bold !== b.drawn.bold) return false;
  return [a.x0 - b.x0, a.x1 - b.x1, (a.x0 + a.x1 - b.x0 - b.x1) / 2].some((d) => Math.abs(d) <= 1.5);
}

/**
 * The words that stand on a few pages as a chapter's name does at their head: where another part's running words
 * stand on other pages, or where two names or more each stand on two pages or more and together make a run; once is
 * enough where a line of the file says the same.
 */
function namesOf(rest: readonly Piece[], same: ReadonlySet<readonly Piece[]>, model: PdfModel, all: number): Piece[][] {
  const said = new Map<string, number>();
  for (const l of model.pages.flatMap((p) => p.lines)) said.set(plain(l.text), (said.get(plain(l.text)) ?? 0) + 1);
  const names = groupsOf(rest.filter((p) => p.side !== "edge" && p.number === null && p.line !== null), (p) => p.text);
  const beside = (g: readonly Piece[], h: readonly Piece[]): boolean => {
    const pages = new Set(g.map((p) => p.page));
    return h !== g && h.every((p) => !pages.has(p.page)) && h.some((p) => samePlace(p, g[0] as Piece));
  };
  const twice = names.filter((g) => g.length >= 2);
  const run = twice.filter((g) => {
    const others = twice.filter((h) => beside(g, h));
    return others.length > 0 && covers(new Set([g, ...others].flat().map((p) => p.page)), all);
  });
  const sure = [...[...same].filter((g) => g[0]?.side !== "edge"), ...run];
  return names.filter((g) => run.includes(g) || (sure.some((h) => beside(g, h)) && (g.length >= 2 || (said.get(g[0]?.text ?? "") ?? 0) >= 2)));
}

/**
 * The first page's own head or foot, as a letterhead is: words set smaller than the body's where the running ones of
 * other pages stand, which this page has none of, and well apart from its text.
 */
function firstOwn(rest: readonly Piece[], running: ReadonlySet<Piece>, model: PdfModel, body: number): Piece[] {
  const [page] = model.pages;
  const own = rest.filter((p) => p.page === 1 && p.side !== "edge" && p.line !== null && p.number === null && p.size <= SMALL * body);
  if (page === undefined) return [];
  const h = displaySize(page).h;
  return own.filter((p) => {
    const others = [...running].filter((r) => r.side === p.side && Math.abs(r.off - p.off) <= LEVEL);
    if (new Set(others.map((r) => r.page)).size < 2 || others.some((r) => r.page === 1)) return false;
    const off = (l: TextLine): number => (p.side === "foot" ? h - l.base : l.base);
    return page.lines.every((l) => l.dir !== 0 || Math.abs(off(l) - p.off) <= 0.5 * p.size || off(l) - p.off > APART * p.size);
  });
}

/** Whether most of a group's pages hold running lines and nothing else, no picture either: its words are all they say. */
function headsNothing(group: readonly Piece[], model: PdfModel, running: ReadonlySet<TextLine>): boolean {
  const bare = group.filter((p) => {
    const page = model.pages[p.page - 1];
    return page !== undefined && page.images.length === 0 && page.lines.every((l) => running.has(l));
  });
  return 2 * bare.length > group.length;
}

/** A page's pieces, and its width. */
interface PageEdge {
  readonly pieces: readonly Piece[];
  readonly width: number;
}

/** The first line of words of each table of the file, which it may repeat above the table on the next page. */
const tableHeads = (model: PdfModel): Set<string> =>
  new Set(
    model.pages.flatMap((p) =>
      p.blocks.flatMap((b) => {
        const ls = b.kind === "table" ? b.lines.flatMap((i) => p.lines[i] ?? []) : [];
        const top = Math.min(...ls.map((l) => l.base));
        const first = ls.filter((l) => l.base - top <= 2).sort((x, y) => x.rect.x0 - y.rect.x0);
        return ls.length === 0 ? [] : [plain(first.map((l) => l.text).join(" ")), ...first.map((l) => plain(l.text))];
      }),
    ),
  );

/** The type size most of the pages' characters are set in. */
function bodySize(model: PdfModel): number {
  const by = new Map<number, number>();
  for (const s of model.pages.flatMap((p) => p.lines.flatMap((l) => l.spans)))
    by.set(s.size, (by.get(s.size) ?? 0) + s.text.length);
  return [...by].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 10;
}

export function runningOf(model: PdfModel): Running {
  const heads = tableHeads(model);
  const edges = model.pages.map(
    (p, k): PageEdge => ({ pieces: piecesOf(p, k + 1, heads), width: displaySize(p).w }),
  );
  const at = (p: Piece): PageEdge => edges[p.page - 1] ?? { pieces: [], width: 0 };
  const pieces = edges.flatMap((e) => e.pieces);
  const seen: Seen = {
    pages: model.pages.filter((p) => p.lines.length > 0 || p.stamps.length > 0).length,
    body: bodySize(model),
    alone: (p) => aloneAt(model, p),
  };
  const wide = (g: readonly Piece[]): boolean => covers(new Set(g.map((p) => p.page)), seen.pages);
  const same = new Set(groupsOf(pieces, (p) => p.text).filter(wide));
  const alike = new Set([...same].flat());
  const rest = pieces.filter((p) => !alike.has(p));
  const forms = groupsOf(rest.filter((p) => p.number !== null), formOf);
  const sure = forms.map((g) => counting(g, seen));
  const counts = sure.map((g, k) => (g.length > 0 ? g : besideCount(forms[k] ?? [], sure.flat())));
  for (const g of namesOf(rest, same, model, seen.pages)) {
    same.add(g);
    for (const p of g) alike.add(p);
  }
  const running = new Set([...alike, ...counts.flat(), ...pieces.filter((p) => p.line === null)]);
  // A head with a line of the body above it on half its pages is the body's too, and what stood under it then may be.
  for (let more = true; more;) {
    more = false;
    for (const g of same) {
      const lines = new Set([...running].flatMap((p) => (p.line === null ? [] : [p.line])));
      const own = 2 * blocked(g, (o) => !running.has(o), at) >= g.length || goesOnAlike(g, model, lines, heads) || headsNothing(g, model, lines);
      if (g.some((p) => p.line === null) || !own) continue;
      for (const p of g) running.delete(p);
      same.delete(g);
      more = true;
    }
  }
  for (const p of firstOwn(rest, running, model, seen.body)) running.add(p);
  // A line goes whole: one with words that stay keeps its running ones.
  const kept = new Set(pieces.flatMap((p) => (p.line !== null && !running.has(p) ? [p.line] : [])));
  const gone = (p: Piece): boolean => running.has(p) && (p.line === null || !kept.has(p.line));
  const counted = new Set(counts.flat());
  // What the file marks as furniture and no page repeats is a part of its own, by its words.
  const single = groupsOf(pieces.filter((p) => !alike.has(p) && !counted.has(p)), (p) => p.text);
  return {
    lines: new Set(pieces.flatMap((p) => (p.line !== null && gone(p) ? [p.line] : []))),
    parts: [...same, ...counts, ...single].flatMap((g): RunningPart[] => {
      const left = g.filter(gone);
      const [first] = left;
      if (first === undefined) return [];
      const count = counted.has(first) && first.number?.parted !== true;
      return [{ side: first.side, pieces: left, counts: count ? { from: ahead(left).from } : null }];
    }),
  };
}

/** Whether no other line of the page stands at a piece's height, as one a subscript hangs from does. */
function aloneAt(model: PdfModel, p: Piece): boolean {
  const lines = model.pages[p.page - 1]?.lines ?? [];
  const own = p.line?.rect;
  if (own === undefined) return true;
  return lines.every((l) => l === p.line || l.rect.bottom <= own.top || l.rect.top >= own.bottom);
}
