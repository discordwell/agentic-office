// The lines that run in the margins of a file's pages: its headers and footers, each the same on several pages at one
// height but for the page's number. Read from what the file marks as such (a page's stamps) and, in a file that marks
// nothing, from the words at the top and foot of its pages.
import type { ObjectDoc } from "../objects/index.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { lookOf, styleBy, type Look } from "../print/look.ts";
import { isWide, type Class } from "../print/script.ts";
import { displaySize, type PageModel, type PageStamp, type PdfModel, type TextBlock, type TextLine } from "../read/index.ts";
import type { Page } from "../words/page.ts";
import { lineChars } from "../words/printed.ts";
import { slotsOf, type Slots } from "./numbers.ts";

export type Row = "top" | "bottom";
export type Col = "left" | "centre" | "right";
/** Words of a running line that stand together: from the paper's side they keep to, or from its middle, in points. */
export interface RunPart {
  readonly text: string;
  readonly col: Col;
  readonly off: number;
  /** Where its ink starts and ends on the page it is read from. */
  readonly x0: number;
  readonly x1: number;
  /** From the baseline of the line's first words. */
  readonly under: number;
}
export interface RunLine {
  readonly row: Row;
  /** Its baseline from the paper's edge on its side. */
  readonly base: number;
  readonly parts: readonly RunPart[];
  /** The figures of its words that count pages. */
  readonly slots: Slots;
  readonly of: PageStamp | TextBlock;
}

/** A line of a page that may run on others. */
interface Seen {
  /** Its page's place in the model, from 0, and the number it had when the file's figures were printed. */
  readonly page: number;
  readonly was: number;
  readonly row: Row;
  readonly base: number;
  readonly wide: number;
  readonly size: number;
  readonly parts: readonly { readonly text: string; readonly x0: number; readonly x1: number; readonly base: number }[];
  readonly text: string;
  readonly key: string;
  readonly of: PageStamp | TextBlock;
}

export const isStamp = (of: PageStamp | TextBlock): of is PageStamp => "drawn" in of;

/** Running lines sit at one height, and from one side, within this many points. */
const SAME_PLACE = 3;
/** The share of the paper, at its top and foot, where the words of a file with no marks may run. */
const MARGIN = 0.13;
const LONG = 160;
const RUNNING: ReadonlySet<string> = new Set(["header", "footer", "page_number"]);

const sizeOf = (l: TextLine): number => Math.max(1, ...l.spans.map((s) => s.size));

/** A line's words with where they start and end, those a wide gap parts apart. */
export function partsOf(l: TextLine): Seen["parts"] {
  const out: { text: string; x0: number; x1: number; base: number }[] = [];
  const wide = 1.5 * sizeOf(l);
  for (const s of l.spans)
    for (let u = 0; u < s.text.length; u++) {
      const [ch, x0, x1, last] = [s.text[u] ?? "", s.xs[2 * u] ?? s.rect.x0, s.xs[2 * u + 1] ?? s.rect.x1, out.at(-1)];
      if (last === undefined || (ch.trim() !== "" && x0 - last.x1 > wide)) out.push({ text: ch, x0, x1, base: l.base });
      else [last.text, last.x1] = [last.text + ch, ch.trim() === "" ? last.x1 : x1];
    }
  return out.flatMap((p) => (p.text.trim() === "" ? [] : [{ ...p, text: p.text.replace(/\s+/gu, " ").trim() }]));
}

/** The usual size of the file's text. */
function bodyOf(model: PdfModel): number {
  const sizes = model.pages.slice(0, 40).flatMap((p) => p.lines.flatMap((l) => Array<number>(Math.ceil(l.text.length / 10)).fill(sizeOf(l))));
  return sizes.sort((a, b) => a - b)[Math.floor(sizes.length / 2)] ?? 11;
}

function linesOn(page: PageModel, at: Pick<Seen, "page" | "was">, body: number): Seen[] {
  const { w, h } = displaySize(page);
  const seen = (row: Row, size: number, parts: Seen["parts"], of: Seen["of"]): Seen[] => {
    const [first] = parts;
    const text = parts.map((p) => p.text).join(" ");
    if (first === undefined || text.length > LONG) return [];
    const words = text.toLowerCase().replace(/\d+/gu, "#");
    return [{ ...at, row, base: row === "top" ? first.base : h - first.base, wide: w, size, parts, text, key: `${row}|${Math.round(2 * size)}|${words}`, of }];
  };
  const stamps = page.stamps.flatMap((s) => {
    const [row] = s.at.split(" ");
    return row === "top" || row === "bottom" ? seen(row, s.size, s.parts.map((p) => ({ ...p, base: s.base })), s) : [];
  });
  const blocks = page.blocks.flatMap((b) => {
    const lines = b.lines.flatMap((k) => page.lines[k] ?? []);
    const plain = lines.length > 0 && lines.length <= 3 && lines.every((l) => l.dir === 0 && !l.invisible && sizeOf(l) <= 1.2 * body);
    const row = b.rect.bottom <= MARGIN * h ? "top" : b.rect.top >= (1 - MARGIN) * h ? "bottom" : null;
    if (!plain || row === null || (lines.length > 1 && !RUNNING.has(b.kind))) return [];
    return seen(row, Math.max(...lines.map(sizeOf)), lines.flatMap(partsOf), b);
  });
  return [...stamps, ...blocks];
}

const middle = (p: { x0: number; x1: number }): number => (p.x0 + p.x1) / 2;
const ends = (s: Seen): { x0: number; x1: number } => ({ x0: s.parts[0]?.x0 ?? 0, x1: s.parts.at(-1)?.x1 ?? 0 });

/** Whether two lines of one key stand at one place: as high, and with one side, or their middle, alike. */
function level(a: Seen, b: Seen): boolean {
  const [p, q] = [ends(a), ends(b)];
  const off = [p.x0 - q.x0, a.wide - p.x1 - (b.wide - q.x1), middle(p) - a.wide / 2 - (middle(q) - b.wide / 2)];
  return Math.abs(a.base - b.base) <= SAME_PLACE && off.some((d) => Math.abs(d) <= SAME_PLACE);
}

/** The side part `k` of a line keeps to, which its wider and narrower words on other pages show, else where it lies. */
function colOf(line: Seen, k: number, mates: readonly Seen[]): Col {
  const spread = (of: (p: { x0: number; x1: number }, wide: number) => number): number => {
    const all = mates.flatMap((m) => (m.parts[k] === undefined ? [] : [of(m.parts[k], m.wide)]));
    return Math.max(...all) - Math.min(...all);
  };
  const by: Record<Col, number> = {
    left: spread((p) => p.x0),
    right: spread((p, wide) => wide - p.x1),
    centre: spread((p, wide) => middle(p) - wide / 2),
  };
  // One figure's ink is narrower than another's by less than this, which tells no side.
  if (Math.max(...Object.values(by)) > 0.3 * line.size) return (["left", "right", "centre"] as const).reduce((a, b) => (by[b] < by[a] - 0.2 ? b : a));
  const p = line.parts[k] ?? { x0: 0, x1: 0 };
  if (Math.abs(middle(p) - line.wide / 2) <= 2) return "centre";
  return line.wide - p.x1 < p.x0 ? "right" : "left";
}

/** How far words are from the side they keep to, or from the middle, on paper `wide` points wide. */
export const offOf = (col: Col, p: { readonly x0: number; readonly x1: number }, wide: number): number =>
  col === "left" ? p.x0 : col === "right" ? wide - p.x1 : middle(p) - wide / 2;

function lineOf(s: Seen, mates: readonly Seen[], slots: Slots): RunLine {
  return {
    row: s.row,
    base: s.base,
    slots,
    of: s.of,
    parts: s.parts.map((p, k) => {
      const col = colOf(s, k, mates);
      return { text: p.text, col, off: offOf(col, p, s.wide), x0: p.x0, x1: p.x1, under: p.base - (s.parts[0]?.base ?? p.base) };
    }),
  };
}

/**
 * The running lines of each page of the file that `own` gives a number, by its place in the model. `count`: the pages
 * the file had when its figures were printed.
 */
export function runningLines(model: PdfModel, own: ReadonlyMap<number, number>, count: number): Map<number, RunLine[]> {
  const body = bodyOf(model);
  const all = [...own].flatMap(([page, was]) => {
    const p = model.pages[page];
    return p === undefined ? [] : linesOn(p, { page, was }, body);
  });
  const out = new Map<number, RunLine[]>();
  for (const group of Map.groupBy(all, (s) => s.key).values())
    for (const s of group) {
      const mates = group.filter((m) => level(m, s)).sort((a, b) => a.was - b.was);
      const slots = slotsOf(s, mates, { count, marked: isStamp(s.of) });
      const pages = new Set(mates.filter((m) => blanked(m.text, slots) === blanked(s.text, slots)).map((m) => m.page)).size;
      const runs = pages >= 3 || (pages === 2 && (isStamp(s.of) || slots.page !== null)) || slots.total !== null;
      if (runs) out.set(s.page, [...(out.get(s.page) ?? []), lineOf(s, mates, slots)]);
    }
  return out;
}

/** A text less the figures that count pages. */
const blanked = (text: string, slots: Slots): string => {
  let k = -1;
  return text.replace(/\d+/gu, (d) => (++k === slots.page || k === slots.total ? "#" : d));
};

/** The characters of a page that a running line of it prints, by PDFium's index. */
export function charsOfRun(p: Page, of: RunLine["of"]): number[] {
  if (!isStamp(of)) return of.lines.flatMap((k) => lineChars(p.page.lines[k] as TextLine, p.chars) ?? []);
  return p.chars.flatMap((c, i) => (c.artifact && c.rect.x0 >= of.rect.x0 - 1 && c.rect.x1 <= of.rect.x1 + 1 && c.origin.y >= of.rect.top && c.origin.y <= of.rect.bottom ? [i] : []));
}

/** How a running line of page `p` looks, its fonts as the page's content draws most of its letters. */
export function lookOfRun(doc: ObjectDoc, p: Page, of: RunLine["of"]): Look | null {
  const chars = charsOfRun(p, of);
  const fontOf = (cls: Class): DrawFont | null => {
    const count = new Map<DrawFont, number>();
    for (const i of chars) {
      const [c, font] = [p.chars[i], p.glyphs[i]?.[0]?.show.state.font];
      if (c !== undefined && font != null && c.ch.trim() !== "" && isWide(c.ch) === (cls === "wide")) count.set(font, (count.get(font) ?? 0) + 1);
    }
    return [...count].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
  };
  const fonts = { wide: fontOf("wide"), plain: fontOf("plain") };
  const font = fonts.plain ?? fonts.wide;
  const plain = isStamp(of)
    ? { size: of.size, colour: of.drawn.color, style: { bold: of.drawn.bold, italic: false, serif: false, fixed: false }, leading: 1.25 }
    : lookOf(doc, of.lines.flatMap((k) => p.page.lines[k] ?? []), 1.25);
  if (plain === null) return null;
  return { ...plain, style: font === null ? plain.style : styleBy(doc, font, plain.style.bold), fonts };
}
