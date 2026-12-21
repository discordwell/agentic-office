// The running heads and feet of a PDF's pages, which the Word file's body leaves out. A piece of a page's head or foot,
// its words set apart from others on their line by a wide gap, runs where the same words stand at one height on page
// after page, or where it is a page number that counts the pages (page-number.ts). A line the file marks as a page's
// furniture (its stamps) runs whatever it says. Everything else stays in the body: lines alike but for their digits
// ("Invoice 1041", "Invoice 1048"), a chapter's heading at the top of its page, and a head with a line of the body
// above it.
import type { PageModel, PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import { numberForm, type NumberForm } from "./page-number.ts";
import { charXs } from "./text.ts";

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

/** The pieces at a page's head and foot: its lines' there, a table's left out, and those of its marked furniture. */
function piecesOf(page: PageModel, n: number, tables: ReadonlySet<string>): Piece[] {
  const { w, h } = displaySize(page);
  const inTable = new Set(page.blocks.flatMap((b) => (b.kind === "table" ? b.lines : [])));
  const piece = (
    p: { text: string; x0: number; x1: number },
    at: { side: Side; base: number; size: number; line: TextLine | null },
  ): Piece => ({
    ...p,
    text: plain(p.text),
    page: n,
    side: at.side,
    size: at.size,
    off: at.side === "foot" ? h - at.base : at.base,
    line: at.line,
    number: numberForm(plain(p.text)),
  });
  const lines = page.lines.flatMap((line, i): Piece[] => {
    if (line.dir === 90 || line.dir === 270) {
      const outer = line.rect.x1 <= ZONE * w || line.rect.x0 >= (1 - ZONE) * w;
      const at = { side: "edge" as const, base: line.base, size: line.spans[0]?.size ?? 10, line };
      return outer && line.covered.length === 0 ? [piece({ text: line.text, x0: line.rect.x0, x1: line.rect.x1 }, at)] : [];
    }
    const side = line.rect.bottom <= ZONE * h ? "head" : line.rect.top >= (1 - ZONE) * h ? "foot" : null;
    if (side === null || line.dir !== 0 || inTable.has(i) || line.covered.length > 0) return [];
    if (tables.has(plain(line.text))) return [];
    const size = line.spans[0]?.size ?? 10;
    return partsOf(line).map((p) => piece(p, { side, base: line.base, size, line }));
  });
  const marked = page.stamps.flatMap((s) => {
    const side: Side = (s.rect.top + s.rect.bottom) / 2 < h / 2 ? "head" : "foot";
    return s.parts.map((p) => piece(p, { side, base: s.base, size: s.size, line: null }));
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

/** Whether a section's page numbers go on, "2-1", "2-2", "3-1": each one more than the last, or 1. */
const goesOn = (group: readonly Piece[]): boolean =>
  group.length >= 2 &&
  [...group]
    .sort((a, b) => a.page - b.page)
    .every((p, k, all) => {
      const [now, before] = [p.number, all[k - 1]?.number];
      return k === 0 || now?.value === 1 || (now?.before === before?.before && now?.value === (before?.value ?? 0) + 1);
    });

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
  const { from } = ahead(group);
  const stepping = group.filter((p) => (p.number?.value ?? 0) - p.page === from);
  if (stepping.length >= 2) return covers(new Set(stepping.map((p) => p.page)), s.pages) ? stepping : [];
  return !n.worded && !n.roman && group.length === 1 && from === 0 && s.alone(first) ? group : [];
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
  const counts = groupsOf(rest.filter((p) => p.number !== null), formOf).map((g) => counting(g, seen));
  const running = new Set([...alike, ...counts.flat(), ...pieces.filter((p) => p.line === null)]);
  // A head with a line of the body above it on half its pages is the body's too, and what stood under it then may be.
  for (let more = true; more;) {
    more = false;
    for (const g of same) {
      if (g.some((p) => p.line === null) || 2 * blocked(g, (o) => !running.has(o), at) < g.length) continue;
      for (const p of g) running.delete(p);
      same.delete(g);
      more = true;
    }
  }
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
