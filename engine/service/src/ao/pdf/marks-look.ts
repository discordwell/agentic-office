// What the few marks on a page with no words are, from its drawing: writing, specks, or marks that may be writing. A
// mark is a run of touching pixels darker, or more coloured, than the paper round them, so pencil, grey print and a
// pale box count as black ink does. Marks of letter size close together on one line, across the page or up it, are
// writing; a small mark on its own is a speck; anything else may be writing, as a signature or initials are.
import type { Pixels } from "../../core/pdf/projection/index.ts";

export interface Look {
  readonly kind: "none" | "specks" | "writing" | "unsure";
  /** For writing: how many lines of it there are, and the share of the way down the page of the first and the last. */
  readonly lines: number;
  readonly from: number;
  readonly to: number;
}

/** The long side a page is drawn at to be looked at so: two pixels to a point of a Letter or A4 page. */
export const LOOK_PX = 1568;

// In pixels of that drawing. Inferred: print of 6 points has letters 6 pixels high, and dust is 1 to 3 points.
const TILE = 32;
const LETTER = { least: 4, tall: 6, most: 90 } as const;
const SPECK = 10;
/** This much darker than the paper is a mark, on paper with no grain. */
const FAINT = 30;
/** Marks past this many are grain or a picture, not a few lines. */
const MOST = 6000;

interface Mark {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
  readonly n: number;
}

const add = (count: Uint32Array, level: number): void => {
  count[level] = (count[level] ?? 0) + 1;
};

/** The paper's colour in each tile, by channel: the level a quarter of the tile's pixels are at or above. */
function paperOf(p: Pixels): { readonly across: number; readonly down: number; readonly at: Uint8Array } {
  const [across, down] = [Math.ceil(p.width / TILE), Math.ceil(p.height / TILE)];
  const at = new Uint8Array(across * down * 3);
  const count = new Uint32Array(256);
  for (let t = 0; t < across * down; t++) {
    const [left, top] = [(t % across) * TILE, Math.floor(t / across) * TILE];
    const [right, bottom] = [Math.min(p.width, left + TILE), Math.min(p.height, top + TILE)];
    for (let k = 0; k < 3; k++) {
      count.fill(0);
      for (let y = top; y < bottom; y++)
        for (let x = left; x < right; x++) add(count, p.rgb[(y * p.width + x) * 3 + k] ?? 255);
      let above = ((right - left) * (bottom - top)) / 4;
      let level = 255;
      while (level > 0 && (above -= count[level] ?? 0) > 0) level--;
      at[t * 3 + k] = level;
    }
  }
  return { across, down, at };
}

/** How far each pixel is under its tile's paper, in the channel it is furthest in. */
function depths(p: Pixels, paper: ReturnType<typeof paperOf>): Uint8Array {
  const out = new Uint8Array(p.width * p.height);
  for (let i = 0; i < out.length; i++) {
    const y = Math.floor(i / p.width);
    const t = Math.floor(y / TILE) * paper.across + Math.floor((i - y * p.width) / TILE);
    let most = 0;
    for (let k = 0; k < 3; k++)
      most = Math.max(most, (paper.at[t * 3 + k] ?? 255) - (p.rgb[i * 3 + k] ?? 255));
    out[i] = most;
  }
  return out;
}

/** The depth a pixel is a mark from: past the paper's own grain, which is how far most pixels are under it. */
function threshold(depth: Uint8Array): number {
  const count = new Uint32Array(256);
  for (const d of depth) add(count, d);
  let left = depth.length * 0.9;
  let grain = 0;
  while (grain < 255 && (left -= count[grain] ?? 0) > 0) grain++;
  return Math.min(90, Math.max(FAINT, 2.5 * grain));
}

/** The runs of touching pixels at least `from` deep, corners counted, or null past MOST of letter size. */
function marksOf(depth: Uint8Array, width: number, from: number): Mark[] | null {
  const seen = new Uint8Array(depth.length);
  const out: Mark[] = [];
  const height = depth.length / width;
  const stack: number[] = [];
  for (let start = 0; start < depth.length; start++) {
    if (seen[start] === 1 || (depth[start] ?? 0) < from) continue;
    const m = { x0: width, y0: height, x1: 0, y1: 0, n: 0 };
    seen[start] = 1;
    stack.push(start);
    for (let i = stack.pop(); i !== undefined; i = stack.pop()) {
      const [x, y] = [i % width, Math.floor(i / width)];
      m.x0 = Math.min(m.x0, x);
      m.x1 = Math.max(m.x1, x + 1);
      m.y0 = Math.min(m.y0, y);
      m.y1 = Math.max(m.y1, y + 1);
      m.n++;
      for (let b = Math.max(0, y - 1); b <= Math.min(height - 1, y + 1); b++)
        for (let a = Math.max(0, x - 1); a <= Math.min(width - 1, x + 1); a++) {
          const j = b * width + a;
          if (seen[j] === 1 || (depth[j] ?? 0) < from) continue;
          seen[j] = 1;
          stack.push(j);
        }
    }
    out.push(m);
    if (out.length > 20 * MOST) return null;
  }
  return out.filter((m) => m.y1 - m.y0 >= LETTER.least).length > MOST ? null : out;
}

const tall = (m: Mark): number => m.y1 - m.y0;
const wide = (m: Mark): number => m.x1 - m.x0;
const turned = (m: Mark): Mark => ({ x0: m.y0, y0: m.x0, x1: m.y1, y1: m.x1, n: m.n });

/** Marks of one size, all filled in, as punched holes are: a row of them is no writing. */
const alike = (row: readonly Mark[]): boolean => {
  const near = (of: (m: Mark) => number): boolean =>
    Math.max(...row.map(of)) - Math.min(...row.map(of)) <= Math.max(2, 0.15 * Math.max(...row.map(of)));
  return near(tall) && near(wide) && row.every((m) => m.n >= 0.7 * tall(m) * wide(m));
};

/** The marks of letter size that stand on one line, each next one close by: four at least, one as tall as a letter. */
function linesOf(marks: readonly Mark[]): Mark[][] {
  const letters = marks
    .filter((m) => tall(m) >= LETTER.least && tall(m) <= LETTER.most && wide(m) >= 2 && wide(m) <= 12 * tall(m))
    .sort((a, b) => a.x0 - b.x0);
  const rows: Mark[][] = [];
  for (const m of letters) {
    const row = rows.find((r) => {
      const last = r.at(-1) ?? m;
      const over = Math.min(last.y1, m.y1) - Math.max(last.y0, m.y0);
      const size = Math.max(tall(last), tall(m));
      return over >= 0.5 * Math.min(tall(last), tall(m)) && m.x0 - last.x1 <= 2 * size && size <= 4 * Math.min(tall(last), tall(m));
    });
    if (row === undefined) rows.push([m]);
    else row.push(m);
  }
  return rows.filter((r) => r.length >= 4 && r.some((m) => tall(m) >= LETTER.tall) && !alike(r));
}

/** The lines the rows stand on: rows beside each other, as a table's columns are, are one line. */
function countOf(rows: readonly (readonly Mark[])[]): number {
  let lines = 0;
  let foot = -1;
  for (const [y0, y1] of rows
    .map((r) => [Math.min(...r.map((m) => m.y0)), Math.max(...r.map((m) => m.y1))] as const)
    .sort((a, b) => a[0] + a[1] - b[0] - b[1])) {
    if ((y0 + y1) / 2 > foot) lines++;
    foot = Math.max(foot, y1);
  }
  return lines;
}

/** The writing's lines, across the page or up it, whichever makes the longer ones. */
function writingOf(marks: readonly Mark[]): { readonly rows: Mark[][]; readonly up: boolean } {
  const across = linesOf(marks);
  const up = linesOf(marks.map(turned));
  const mean = (rows: Mark[][]): number => (rows.length === 0 ? 0 : rows.flat().length / rows.length);
  return mean(up) > mean(across) ? { rows: up, up: true } : { rows: across, up: false };
}

/** Whether the paper changes colour at once between two tiles well inside the page, as at a pale box's edge. */
function steps(paper: ReturnType<typeof paperOf>, from: number): boolean {
  const { across, down, at } = paper;
  const far = (t: number, u: number): boolean =>
    [0, 1, 2].some((k) => Math.abs((at[t * 3 + k] ?? 0) - (at[u * 3 + k] ?? 0)) >= from);
  for (let y = 2; y < down - 3; y++)
    for (let x = 2; x < across - 3; x++) {
      const t = y * across + x;
      if (far(t, t + 1) || far(t, t + across)) return true;
    }
  return false;
}

/** What the marks on a drawing LOOK_PX on its long side are. */
export function lookAt(p: Pixels): Look {
  const none = { lines: 0, from: 0, to: 0 };
  const paper = paperOf(p);
  const depth = depths(p, paper);
  const from = threshold(depth);
  const marks = marksOf(depth, p.width, from);
  if (marks === null) return { kind: "unsure", ...none };
  // A scan's own edge or shadow: a narrow mark along a side of the page.
  const [w, h] = [p.width, p.height];
  const edge = (m: Mark): boolean =>
    (Math.min(m.x0, w - m.x1) <= SPECK && wide(m) <= 0.04 * w) ||
    (Math.min(m.y0, h - m.y1) <= SPECK && tall(m) <= 0.04 * h);
  const inside = marks.filter((m) => !edge(m));
  const { rows, up } = writingOf(inside);
  if (rows.length > 0) {
    const middles = rows.flat().map((m) => (up ? m.x0 + m.x1 : m.y0 + m.y1) / 2 / h);
    return { kind: "writing", lines: countOf(rows), from: Math.min(...middles), to: Math.max(...middles) };
  }
  const large = inside.some((m) => tall(m) > SPECK || wide(m) > SPECK);
  if (large || steps(paper, from)) return { kind: "unsure", ...none };
  return { kind: marks.length === 0 ? "none" : "specks", ...none };
}
