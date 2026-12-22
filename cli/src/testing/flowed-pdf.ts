// Paragraphs poured into the columns of made-up pages, as a page layout pours them: each line as full as its words
// allow, a paragraph the foot of one box cuts going on at the head of the next. Words are drawn in drawn-pdf.ts's font
// of known widths, so a line ends where the next word has no room.
import { drawnPdf, inAny, widthInAny, words } from "./drawn-pdf.ts";

export interface FlowText {
  readonly text: string;
  /** A heading, in bold capitals and small; else text. */
  readonly head?: true;
  /** A list item's marker, its words set in from it. */
  readonly mark?: string;
}

/** A column of a page: where it starts, and its first and last baseline, from the page's top. */
export interface Box {
  readonly page: number;
  readonly x: number;
  readonly from: number;
  readonly to: number;
}

export interface Setting {
  readonly width: number;
  readonly size: number;
  /** Every line but a paragraph's last drawn out to both edges. */
  readonly even?: boolean;
}

const IN = 18;

/** A text in lines no wider than `width`. */
function wrapped(text: string, width: number, size: number): string[] {
  const out: string[] = [];
  for (const word of text.split(" ")) {
    const last = out.at(-1);
    if (last !== undefined && widthInAny(`${last} ${word}`, size) <= width) out[out.length - 1] = `${last} ${word}`;
    else out.push(word);
  }
  return out;
}

/** A line's words, a word at a time, the room left in it shared out between them. */
function spread(x: number, down: number, line: string, width: number, size: number): string[] {
  const each = line.split(" ");
  const gap = (width - each.reduce((n, w) => n + widthInAny(w, size), 0)) / Math.max(1, each.length - 1);
  let at = x;
  return each.map((w) => {
    const op = inAny(at, down, w, size);
    at += widthInAny(w, size) + gap;
    return op;
  });
}

/** The pages' drawing of `paras` poured into `boxes`, after what `over` draws on each page. */
export function flowed(paras: readonly FlowText[], boxes: readonly Box[], { width, size, even = false }: Setting, over: readonly (readonly string[])[] = []): string[][] {
  const pages: string[][] = Array.from({ length: Math.max(...boxes.map((b) => b.page)) + 1 }, (_, k) => [...(over[k] ?? [])]);
  const pitch = 1.2 * size;
  let [box, down] = [0, boxes[0]?.from ?? 0];
  for (const p of paras) {
    const inset = p.mark === undefined ? 0 : IN;
    const lines = p.head === true ? [p.text] : wrapped(p.text, width - inset, size);
    lines.forEach((line, k) => {
      if (down > (boxes[box]?.to ?? Infinity)) [box, down] = [box + 1, boxes[box + 1]?.from ?? 0];
      const b = boxes[box];
      if (b === undefined) throw new Error("the boxes are too small for the words");
      const ops = pages[b.page] as string[];
      if (p.mark !== undefined && k === 0) ops.push(inAny(b.x, down, p.mark, size));
      if (p.head === true) ops.push(words(b.x, down, line, `B ${size + 2}`));
      else if (even && k < lines.length - 1) ops.push(...spread(b.x + inset, down, line, width - inset, size));
      else ops.push(inAny(b.x + inset, down, line, size));
      down += pitch;
    });
    down += 0.6 * size;
  }
  return pages;
}

export const flowedPdf = (...args: Parameters<typeof flowed>): Uint8Array => drawnPdf(flowed(...args));
