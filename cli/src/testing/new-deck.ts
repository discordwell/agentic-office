// A deck made from nothing, as an agent makes one: ao new, a file a slide with no anchor in it, one save.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { fitSlide, layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import { readDeck, type DeckModel, type SlideModel } from "@agentic-office/service/core/pml";
import type { Box, PartName } from "@agentic-office/types";
import { ao } from "./deck-folder.ts";
import { written } from "./files.ts";

export interface NewDeck {
  readonly file: string;
  /** The save's answer. */
  readonly saved: string;
}

/** A new deck with these slides after its empty cover, saved; its first is slide 2. */
export async function newDeck(...slides: readonly string[]): Promise<NewDeck> {
  const file = written("Fresh.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  for (const [i, text] of slides.entries())
    writeFileSync(
      join(`${file}.ao`, `slides/01${String.fromCodePoint(97 + i)}.md`),
      `${text}\n`,
    );
  return { file, saved: (await ao("save", file)).text };
}

/** An XML part of the deck as the file holds it. */
export function partOf(file: string, name: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, name as PartName) : undefined;
  if (read?.ok !== true) throw new Error(`${name} does not read`);
  return read.xml.text;
}

export const slideXml = (file: string, n: number): string =>
  partOf(file, `/ppt/slides/slide${n}.xml`);

/** The layout named `name` of a deck ao new made. */
export function layoutNamed(file: string, name: string): string {
  for (let k = 1; k <= 10; k++) {
    const xml = partOf(file, `/ppt/slideLayouts/slideLayout${k}.xml`);
    if (xml.includes(`<p:cSld name="${name}">`)) return xml;
  }
  throw new Error(`no layout is named ${name}`);
}

/** Where the ink of each piece of slide n starts from the left, in inches: its words, or a table's, a card's or a band's edge. */
export function inkLefts(file: string, n: number): number[] {
  const { model, slide } = slideOf(file, n);
  return fitSlide(model, slide, packMetrics()).pieces.flatMap((e) =>
    e.ink === null ? [] : [Math.round((e.ink.x / 914_400) * 100) / 100],
  );
}

/** The space in inches between the words of slide n's title and the highest of its pieces under it. */
export function underTitle(file: string, n: number): number {
  const { model, slide } = slideOf(file, n);
  const ends = fitSlide(model, slide, packMetrics()).pieces.map((e) => (e.ink === null ? 0 : e.ink.y + e.ink.h));
  const of = slide.pieces.map((p, i) => ({ box: p.box, end: ends[i] ?? 0, ph: p.placeholder?.type }));
  const title = of.find((p) => p.ph === "title")?.end ?? 0;
  return (Math.min(...of.filter((p) => p.ph !== "title" && p.box.y > title / 2).map((p) => p.box.y)) - title) / 914_400;
}

export function slideOf(file: string, n: number): { readonly model: DeckModel; readonly slide: SlideModel } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  if (read?.ok !== true) throw new Error("the deck does not read");
  const slide = read.model.slides[n - 1];
  if (slide === undefined) throw new Error(`no slide ${n}`);
  return { model: read.model, slide };
}

/** How many lines each cell of slide n's table draws its words on, row by row. */
export function cellLines(file: string, n: number): number[][] {
  const { model, slide } = slideOf(file, n);
  const at = slide.pieces.findIndex((p) => p.table !== null);
  const table = slide.pieces[at]?.table;
  if (table == null) throw new Error(`slide ${n} has no table`);
  return table.rows.map((row, r) =>
    row.cells.map((cell, c) => {
      const box = { x: 0, y: 0, w: table.cols[c] ?? 0, h: 0 } as Box;
      const where = { piece: [at], cell: [r, c] } as const;
      const { lines } = layoutBody(cell.text, box, model, slide, where, packMetrics());
      return lines.reduce((a, b) => a + b, 0);
    }),
  );
}
