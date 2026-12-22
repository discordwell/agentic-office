// How a file sets its pages, for a line on a page that has no print of its own to go by: the heading that opens its
// pages and how far down it stands, the smaller headings under it, the text with its line spacing, its sides and
// whether it fills them, and how far one stands under the other. Each is what most of the file's pages show.
import type { ObjectDoc } from "../objects/index.ts";
import { displaySize, type PageModel, type PdfModel, type TextLine } from "../read/index.ts";
import { linesOf, lookOf, type Look } from "./look.ts";

/** What a line is to its page: the heading that opens it, one under that, text, a contents entry, a list's item. */
export type Role = "open" | "part" | "text" | "entry" | "item";
/** Where the lines of a role start, end or have their middle. */
export interface Stand {
  readonly side: "left" | "centre";
  readonly x: number;
}

const RUNNING: ReadonlySet<string> = new Set(["header", "footer", "page_number", "form_area"]);
const ENTRY = /(?:\.\s*){3,}(?:\d{1,3}|[ivx]+)$/u;
/** The pages looked at, the nearest first. */
const PAGES = 40;
/** The least a kind of heading opens of the pages the commonest one does, to be the one that opens them. */
const SHARE = 0.25;

interface Piece {
  readonly page: number;
  readonly model: PageModel;
  readonly lines: readonly [TextLine, ...TextLine[]];
  /** The first of its page. */
  readonly opens: boolean;
  readonly heading: boolean;
  readonly entry: boolean;
  readonly item: boolean;
}
const linesIn = (pieces: readonly Piece[]): number => pieces.reduce((n, p) => n + p.lines.length, 0);
const last = (p: Piece): TextLine => p.lines.at(-1) ?? p.lines[0];
/** Where a line's first letter starts and where the letter after its last would. */
const leftOf = (l: TextLine): number => l.spans[0]?.xs[0] ?? l.rect.x0;
const rightOf = (l: TextLine): number => l.spans.at(-1)?.xs.at(-1) ?? l.rect.x1;
const middleOf = (l: TextLine): number => (leftOf(l) + rightOf(l)) / 2;
const sizeOf = (l: TextLine): number => Math.max(1, ...l.spans.map((s) => s.size));
/** A heading's look, as one is told from another. */
const keyOf = (p: Piece): string => {
  const s = p.lines[0].spans[0];
  return `${Math.round(2 * sizeOf(p.lines[0]))} ${s?.color ?? ""} ${s?.font ?? ""} ${s?.bold === true}`;
};

/** The commonest of some measures, those within half a point of each other as one; null for none. */
function commonest(all: readonly number[]): number | null {
  const near = all.map((a) => all.filter((b) => Math.abs(a - b) <= 0.5));
  const best = near.reduce((a, b) => (b.length > a.length ? b : a), near[0] ?? []);
  return best.length === 0 ? null : best.reduce((a, b) => a + b, 0) / best.length;
}

function piecesOf(model: PdfModel, near: number): Piece[] {
  const pages = [...model.pages.keys()].filter((k) => k !== near).sort((a, b) => Math.abs(a - near) - Math.abs(b - near) || b - a);
  const all = pages.slice(0, PAGES).flatMap((k) => {
    const page = model.pages[k];
    const blocks = page?.blocks.filter((b) => !RUNNING.has(b.kind)) ?? [];
    return blocks.flatMap((b, n): Piece[] => {
      const [first, ...rest] = page === undefined || b.kind === "table" ? [] : linesOf(page, b);
      if (page === undefined || first === undefined) return [];
      const entry = ENTRY.test(b.text);
      return [{ page: k, model: page, lines: [first, ...rest], opens: n === 0, heading: b.kind === "heading" && !entry, entry, item: b.kind === "list_item" && !entry }];
    });
  });
  // A line of code or a label, set smaller than the text, is no heading.
  const text = all.filter((p) => !p.heading).flatMap((p) => p.lines.map(sizeOf)).sort((a, b) => a - b);
  const body = text[Math.floor(text.length / 2)] ?? 0;
  const real = all.filter((p) => !p.heading || sizeOf(p.lines[0]) > body - 0.5);
  const left = commonest(all.filter((p) => !p.heading).map((p) => leftOf(p.lines[0]))) ?? 0;
  // The first page's title and names, set in from the text's side, are a pattern for headings where the file has no other.
  const titles = (p: Piece): boolean => p.heading && p.page === 0 && leftOf(p.lines[0]) > left + 2;
  return real.some((p) => p.heading && !titles(p)) ? real.filter((p) => !titles(p)) : real;
}

type Kind = readonly [string, readonly Piece[]];
const kindsOf = (pieces: readonly Piece[]): Kind[] => [...Map.groupBy(pieces, keyOf)];
const sizeOfKind = ([, [first]]: Kind): number => (first === undefined ? 0 : sizeOf(first.lines[0]));

/**
 * The kind of heading that opens the file's pages: the largest of those that open many. Where one opens the first
 * page alone, it is the file's title, and the largest kind that stands more than once in the file goes before it; the
 * largest of any where none opens a page.
 */
function openingKey(pieces: readonly Piece[]): string | null {
  const headings = pieces.filter((p) => p.heading);
  const openers = kindsOf(headings.filter((p) => p.opens));
  const inside = openers.filter(([, g]) => g.some((p) => p.page > 0));
  const most = Math.max(0, ...inside.map(([, g]) => g.length));
  const many = inside.length > 0 ? inside.filter(([, g]) => g.length >= SHARE * most) : kindsOf(headings).filter(([, g]) => g.length > 1);
  return ([many, openers, kindsOf(headings)].find((k) => k.length > 0) ?? []).sort((a, b) => sizeOfKind(b) - sizeOfKind(a))[0]?.[0] ?? null;
}

export class House {
  private readonly doc: ObjectDoc;
  private readonly page: PageModel;
  private readonly by: ReadonlyMap<Role, readonly Piece[]>;
  private readonly steps = new Map<string, number[]>();
  private readonly looks = new Map<Role, Look | null>();
  /** `near`: the page the line goes on, from 0. */
  constructor(doc: ObjectDoc, model: PdfModel, near: number) {
    [this.doc, this.page] = [doc, model.pages[near] as PageModel];
    const pieces = piecesOf(model, near);
    const opening = openingKey(pieces);
    const roleOf = (p: Piece): Role => (p.heading ? (keyOf(p) === opening ? "open" : "part") : p.entry ? "entry" : p.item ? "item" : "text");
    this.by = Map.groupBy(pieces, roleOf);
    pieces.forEach((p, k) => {
      const over = pieces[k - 1];
      if (over === undefined || over.page !== p.page) return;
      const [a, b] = [last(over), p.lines[0]];
      const step = b.base - a.base;
      if (step <= 0.9 * sizeOf(b) || step > 6 * sizeOf(b) || a.rect.x0 > b.rect.x1 || b.rect.x0 > a.rect.x1) return;
      const key = `${roleOf(over)} ${roleOf(p)}`;
      this.steps.set(key, [...(this.steps.get(key) ?? []), step]);
    });
  }

  private of(role: Role): readonly Piece[] {
    const own = this.by.get(role) ?? [];
    // Of the text, its commonest face and size: lines of code and small print among it are set in their own way.
    if (role === "text") return kindsOf(own).reduce<readonly Piece[]>((a, [, b]) => (linesIn(b) > linesIn(a) ? b : a), []);
    if (role !== "part") return own;
    // Of several kinds no larger than the opening one, the commonest.
    const size = sizeOfKind(["", this.by.get("open") ?? []]);
    const kinds = kindsOf(own).filter((k) => sizeOfKind(k) <= size);
    return kinds.reduce<readonly Piece[]>((a, [, b]) => (b.length > a.length ? b : a), []);
  }

  look(role: Role): Look | null {
    const had = this.looks.get(role);
    if (had !== undefined) return had;
    const pieces = this.of(role);
    if (role === "part" && pieces.length === 0) return this.between();
    const steps = pieces.flatMap((p) => p.lines.slice(1).map((l, k) => (l.base - (p.lines[k]?.base ?? l.base)) / sizeOf(l)));
    const leading = commonest(steps.filter((s) => s > 0.9 && s < 2.5).map((s) => 20 * s));
    const look = lookOf(this.doc, pieces.flatMap((p) => p.lines), leading === null ? 1.25 : leading / 20);
    this.looks.set(role, look);
    return look;
  }

  /** A heading under the opening one of a file that shows none: bold, half way from the text's size to that one's. */
  private between(): Look | null {
    const [open, text] = [this.look("open"), this.look("text")];
    if (open === null || text === null) return open;
    return { ...open, size: Math.max(text.size, Math.round(open.size + text.size) / 2), style: { ...open.style, bold: true }, fonts: open.style.bold ? open.fonts : { wide: null, plain: null } };
  }

  /** The baseline a page's first line of a role stands on, on the file's pages of this size. */
  base(role: Role): number | null {
    const { w, h } = displaySize(this.page);
    const same = this.of(role).filter((p) => p.opens && Math.abs(displaySize(p.model).w - w) < 1 && Math.abs(displaySize(p.model).h - h) < 1);
    return commonest(same.map((p) => p.lines[0].base));
  }

  /** How far a line of one role stands under a line of another, from baseline to baseline. */
  step(from: Role, to: Role): number | null {
    return commonest(this.steps.get(`${from} ${to}`) ?? []);
  }

  /** The left side of a role's lines, or their middle where that is what they share. */
  stand(role: Role): Stand | null {
    const lines = this.of(role).flatMap((p) => p.lines);
    const lefts = lines.map(leftOf);
    const middles = lines.map(middleOf);
    const [left, middle] = [commonest(lefts), commonest(middles)];
    if (left === null || middle === null) return null;
    const share = (all: readonly number[], x: number): number => all.filter((v) => Math.abs(v - x) <= 1).length;
    const text = role === "text" ? null : this.stand("text");
    const onPaper = Math.abs(middle - displaySize(this.page).w / 2) < 2 && (text === null || Math.abs(left - text.x) > 2);
    if (onPaper && share(middles, middle) >= share(lefts, left)) return { side: "centre", x: middle };
    const x = Math.min(...lefts.filter((v) => Math.abs(v - left) <= 1));
    // A large letter's ink starts further in than a small one's at the same side.
    return { side: "left", x: text !== null && text.side === "left" && Math.abs(x - text.x) < 2 ? text.x : x };
  }

  /** The ends of the text's lines but a paragraph's last. */
  private ends(): number[] {
    return this.of("text").flatMap((p) => p.lines.slice(0, -1).map(rightOf));
  }

  /** How far right the text runs, where enough of its lines show it. */
  right(): number | null {
    const ends = this.ends();
    return ends.length < 6 ? null : Math.max(...ends);
  }

  /** Whether the text's lines run from side to side. */
  filled(): boolean {
    const ends = this.ends();
    const right = Math.max(...ends);
    return ends.length >= 3 && ends.filter((x) => right - x < 1.5).length > 0.7 * ends.length;
  }
}
