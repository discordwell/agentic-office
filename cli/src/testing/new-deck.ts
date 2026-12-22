// A deck made from nothing, as an agent makes one: ao new, a file a slide with no anchor in it, one save.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import { readDeck } from "@agentic-office/service/core/pml";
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
  for (let k = 1; k <= 9; k++) {
    const xml = partOf(file, `/ppt/slideLayouts/slideLayout${k}.xml`);
    if (xml.includes(`<p:cSld name="${name}">`)) return xml;
  }
  throw new Error(`no layout is named ${name}`);
}

/** How many lines each cell of slide n's table draws its words on, row by row. */
export function cellLines(file: string, n: number): number[][] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  if (read?.ok !== true) throw new Error("the deck does not read");
  const slide = read.model.slides[n - 1];
  const at = slide?.pieces.findIndex((p) => p.table !== null) ?? -1;
  const table = slide?.pieces[at]?.table;
  if (slide === undefined || table == null) throw new Error(`slide ${n} has no table`);
  return table.rows.map((row, r) =>
    row.cells.map((cell, c) => {
      const box = { x: 0, y: 0, w: table.cols[c] ?? 0, h: 0 } as Box;
      const where = { piece: [at], cell: [r, c] } as const;
      const { lines } = layoutBody(cell.text, box, read.model, slide, where, packMetrics());
      return lines.reduce((a, b) => a + b, 0);
    }),
  );
}
