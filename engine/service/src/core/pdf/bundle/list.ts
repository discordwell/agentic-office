// The list in front of a bundle: its title, and a line for each paper with its name, dots and the page it begins on. It
// is laid out before anything is written, since how many pages it takes moves every paper.
import { textWidth, type DrawFont } from "../fill/fonts.ts";

export interface ListEntry {
  readonly name: string;
  /** What the page it begins on shows as its number. */
  readonly page: string;
}

/** Words at a place of a page shown upright: from its left edge, and down to their baseline. */
export interface ListWords {
  readonly text: string;
  readonly size: number;
  readonly x: number;
  readonly base: number;
  readonly bold: boolean;
}
export interface ListPage {
  readonly words: readonly ListWords[];
  /** The box of each entry on the page, by its place in the list. */
  readonly links: readonly { readonly entry: number; readonly x0: number; readonly top: number; readonly x1: number; readonly bottom: number }[];
}

/** The most lines a name takes; the rest of a longer one is dots. */
const LONGEST = 5;
const [TITLE, SIZE, PITCH] = [18, 11, 16];
/** Room between the name, the dots and the number, in points. */
const APART = 6;
/** The least a line of dots is worth. */
const DOTS = 12;

export interface ListFonts {
  readonly plain: DrawFont;
  readonly bold: DrawFont;
}

const widthOf = (font: DrawFont, text: string, size: number): number => textWidth(font, font.encode(text).codes, size);

/** A text in lines no wider than `room`; a word that is wider is cut. */
function lines(font: DrawFont, text: string, size: number, room: number): string[] {
  const out: string[] = [];
  let line = "";
  const fits = (t: string): boolean => widthOf(font, t, size) <= room;
  for (const word of text.trim().split(/\s+/u)) {
    const longer = line === "" ? word : `${line} ${word}`;
    if (fits(longer)) {
      line = longer;
      continue;
    }
    if (line !== "") out.push(line);
    line = "";
    for (const c of word) {
      if (line !== "" && !fits(line + c)) {
        out.push(line);
        line = "";
      }
      line += c;
    }
  }
  return [...out, ...(line === "" && out.length > 0 ? [] : [line])];
}

/** The list on pages `w` by `h`, whose foot is left free for a page number. */
export function listPages(title: string, entries: readonly ListEntry[], fonts: ListFonts, { w, h }: { readonly w: number; readonly h: number }): ListPage[] {
  const side = Math.min(72, w / 8);
  const [x0, x1] = [side, w - side];
  const [first, last] = [Math.min(72, h / 8), h - Math.min(72, h / 8)];
  const pages: { words: ListWords[]; links: ListPage["links"][number][] }[] = [{ words: [], links: [] }];
  const here = (): { words: ListWords[]; links: ListPage["links"][number][] } => pages.at(-1) ?? { words: [], links: [] };
  let y = first;
  for (const text of lines(fonts.bold, title, TITLE, x1 - x0)) {
    y += TITLE * 1.2;
    here().words.push({ text, size: TITLE, x: x0, base: y, bold: true });
  }
  y += PITCH;
  const numbers = Math.max(...entries.map((e) => widthOf(fonts.plain, e.page, SIZE)), 0);
  entries.forEach((e, entry) => {
    const all = lines(fonts.plain, e.name, SIZE, x1 - x0 - numbers - DOTS - 2 * APART);
    const own = all.length <= LONGEST ? all : [...all.slice(0, LONGEST - 1), `${(all[LONGEST - 1] ?? "").slice(0, -3)}...`];
    if (y + own.length * PITCH > last && here().words.length > 0) {
      pages.push({ words: [], links: [] });
      y = first;
    }
    const top = y + PITCH - SIZE;
    own.forEach((text, k) => {
      y += PITCH;
      here().words.push({ text, size: SIZE, x: x0, base: y, bold: false });
      if (k < own.length - 1) return;
      const [from, to] = [x0 + widthOf(fonts.plain, text, SIZE) + APART, x1 - widthOf(fonts.plain, e.page, SIZE)];
      const dot = widthOf(fonts.plain, " .", SIZE);
      const count = Math.floor((to - APART - from) / dot);
      if (count > 0) here().words.push({ text: " .".repeat(count), size: SIZE, x: to - APART - count * dot, base: y, bold: false });
      here().words.push({ text: e.page, size: SIZE, x: to, base: y, bold: false });
    });
    here().links.push({ entry, x0, top, x1, bottom: y + SIZE / 3 });
    y += PITCH / 4;
  });
  return pages;
}
