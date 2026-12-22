// What draws each letter a page prints: the glyphs its show operators draw, placed as a viewer places them, and for
// each character PDFium reads the glyph that draws it. The same letter drawn again at nearly the same place, as a
// shadow or an outline is, is a further layer of the same words.
import type { ObjectDoc } from "../objects/index.ts";
import type { PathDrawn } from "../content/path.ts";
import { point, times, walkContent, type Mark, type Show } from "../content/walk.ts";
import { isGenerated, toDisplayPoint, type EngineChar, type PageNode } from "../read/index.ts";
import { contentStreams } from "../read/pages.ts";

interface Point {
  readonly x: number;
  readonly y: number;
}
export interface DrawnGlyph {
  readonly show: Show;
  /** Its place among the show operator's glyphs. */
  readonly k: number;
  /** Its origin on the baseline, and where the next glyph starts, in display space. */
  readonly from: Point;
  readonly to: Point;
  /** The characters its font says it stands for. */
  readonly text: string | null;
}
export interface DrawnPage {
  readonly glyphs: readonly DrawnGlyph[];
  /** The marked-content sequences open around each show operator, the outermost first. */
  readonly marks: ReadonlyMap<Show, readonly Mark[]>;
  readonly paths: readonly PathDrawn[];
}

export function drawnPage(doc: ObjectDoc, node: PageNode): DrawnPage {
  const glyphs: DrawnGlyph[] = [];
  const marks = new Map<Show, readonly Mark[]>();
  const paths: PathDrawn[] = [];
  let open: Mark[] = [];
  walkContent(
    doc,
    contentStreams(doc, node).map((s) => doc.decoded(s)),
    node.resources,
    {
      paint: () => undefined,
      path: (p) => paths.push(p),
      enters: () => true,
      mark: (m) => {
        open = m.op === "EMC" ? open.slice(0, -1) : [...open, m];
      },
      show: (show) => {
        marks.set(show, open);
        const { font, rise } = show.state;
        const at = (x: number): Point => {
          const u = point(show.start, x, rise);
          return toDisplayPoint(node, u.x, u.y);
        };
        show.glyphs.forEach((g, k) => {
          glyphs.push({ show, k, from: at(g.x), to: at(g.x + g.w), text: font?.char(g.code) ?? null });
        });
      },
    },
  );
  return { glyphs, marks, paths };
}

/** The most a character's origin stands off the glyph that draws it, in ems: PDFium rounds each width to a unit. */
const OFF = 0.25;
/** And off its baseline. */
const ACROSS = 0.12;

const CELL = 8;
const cellOf = (x: number, y: number): string => `${Math.floor(x / CELL)} ${Math.floor(y / CELL)}`;

/** The glyphs of a page by where they stand. */
class Near {
  private readonly cells = new Map<string, DrawnGlyph[]>();
  constructor(glyphs: readonly DrawnGlyph[]) {
    for (const g of glyphs) {
      const key = cellOf(g.from.x, g.from.y);
      this.cells.set(key, [...(this.cells.get(key) ?? []), g]);
    }
  }
  /** Those within `reach` of a point, across either way. */
  at(p: Point, reach: number): DrawnGlyph[] {
    const out: DrawnGlyph[] = [];
    for (let x = Math.floor((p.x - reach) / CELL); x <= Math.floor((p.x + reach) / CELL); x++)
      for (let y = Math.floor((p.y - reach) / CELL); y <= Math.floor((p.y + reach) / CELL); y++)
        out.push(...(this.cells.get(`${x} ${y}`) ?? []));
    return out;
  }
}

/** How far a glyph stands off a character's origin, in ems; null past what one of them can. */
function offBy(c: EngineChar, g: DrawnGlyph): number | null {
  const em = Math.max(c.size, 1);
  const [dx, dy] = [(g.from.x - c.origin.x) / em, (g.from.y - c.origin.y) / em];
  const upright = Math.abs(g.to.x - g.from.x) >= Math.abs(g.to.y - g.from.y);
  const [along, across] = upright ? [dx, dy] : [dy, dx];
  return Math.abs(along) > OFF || Math.abs(across) > ACROSS ? null : Math.hypot(dx, dy);
}

/** A character as compared: PDFium gives a hyphen that ends a line as U+0002. */
const said = (ch: string): string => (ch === "\u0002" ? "-" : ch.normalize("NFKC"));
const draws = (g: DrawnGlyph, c: EngineChar): boolean =>
  g.text !== null && said(g.text).includes(said(c.ch));

/**
 * The characters PDFium gives one place, as it does those of a text a mark says its letters stand for (/ActualText),
 * and those of a ligature: from `i` to the end this returns. A blank a page leaves by a move has its next letter's.
 */
function placedAsOne(chars: readonly EngineChar[], i: number): number {
  const c = chars[i];
  if (c === undefined || isGenerated(c) || c.ch.trim() === "") return i + 1;
  let end = i + 1;
  for (; end < chars.length; end++) {
    const n = chars[end];
    if (n === undefined || isGenerated(n) || n.obj !== c.obj || n.origin.x !== c.origin.x || n.origin.y !== c.origin.y) break;
  }
  return end;
}

/** The glyphs from the one at `k` that draw `text` letter for letter; a letter of none where they draw another text. */
function inOrder(text: readonly string[], glyphs: readonly DrawnGlyph[], k: number): (DrawnGlyph | null)[] {
  const out: (DrawnGlyph | null)[] = [];
  for (let g = k; out.length < text.length; g++) {
    const glyph = glyphs[g];
    const drawn = [...(glyph?.text ?? "")].map(said).join("");
    const rest = text.slice(out.length).map(said);
    if (glyph === undefined || drawn === "") return text.map(() => null);
    if (drawn.trim() === "" && rest[0]?.trim() !== "") continue;
    while (drawn.trim() !== "" && rest[0]?.trim() === "") {
      rest.shift();
      out.push(null);
    }
    let n = 0;
    while (n < rest.length && rest.slice(0, n).join("").length < drawn.length) n++;
    if (rest.slice(0, n).join("") !== drawn) return text.map(() => null);
    for (let j = 0; j < n; j++) out.push(glyph);
  }
  return out;
}

/** Each character's glyphs: the one that draws it, then any that draw the same letter over or beside it. */
export function glyphsOf(
  chars: readonly EngineChar[],
  glyphs: readonly DrawnGlyph[],
): (readonly DrawnGlyph[])[] {
  const near = new Near(glyphs);
  const place = new Map(glyphs.map((g, k) => [g, k]));
  const main = new Set<DrawnGlyph>();
  const nearest = (c: EngineChar): DrawnGlyph | null =>
    near
      .at(c.origin, OFF * Math.max(c.size, 1))
      .flatMap((g) => {
        const off = offBy(c, g);
        return off === null ? [] : [{ g, off: off + (draws(g, c) ? 0 : OFF) }];
      })
      .sort((a, b) => a.off - b.off)[0]?.g ?? null;
  const first: (DrawnGlyph | null)[] = [];
  while (first.length < chars.length) {
    const i = first.length;
    const as = chars.slice(i, placedAsOne(chars, i));
    const [c] = as;
    const g = c === undefined || isGenerated(c) || c.ch.trim() === "" ? null : nearest(c);
    // One glyph's letters have its ink; a text a mark says is spread over the ink of all it stands for.
    if (g !== null && as.some((x) => x.rect.x0 !== c?.rect.x0 || x.rect.top !== c.rect.top)) first.push(...inOrder(as.map((x) => x.ch), glyphs, place.get(g) ?? 0));
    else first.push(...as.map(() => g));
  }
  chars.forEach((c, i) => {
    if (c.ch.trim() === "") first[i] = null;
  });
  for (const g of first) if (g !== null) main.add(g);
  return chars.map((c, i) => {
    const g = first[i] ?? null;
    if (g === null) return [];
    const again = near
      .at(g.from, OFF * c.size)
      .filter((x) => x !== g && !main.has(x) && x.text === g.text && offBy({ ...c, origin: g.from }, x) !== null);
    return [g, ...again];
  });
}

/** Text space's first axis in display space at a show operator: the move of one unit along. */
export function unitOf(show: Show, node: PageNode): Point {
  const m = times([1, 0, 0, 1, 1, 0], show.start);
  const a = toDisplayPoint(node, show.start[4], show.start[5]);
  const b = toDisplayPoint(node, m[4], m[5]);
  return { x: b.x - a.x, y: b.y - a.y };
}
