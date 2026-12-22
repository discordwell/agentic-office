// A slide's flow chart for one test: boxes of words, 1.60 by 0.80 in, and the connectors glued to them, as PowerPoint
// writes them, with what a test reads of a connector: its line in the folder and its XML in the file.
import { readFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { expect } from "vitest";
import { ao, reread, slidePath } from "./deck-folder.ts";
import { written } from "./files.ts";
import { deckPart, smallDeck, titleOf } from "./small-deck.ts";

type Connector = Extract<GPiece, { kind: "connector" }>;

/** A box of words named by them, `geom` a rounded rectangle when absent. */
export const step = (text: string, x: number, y: number, geom = "roundRect"): GPiece => ({
  kind: "shape",
  name: text,
  geom,
  box: box(x, y, 1.6, 0.8),
  body: { paras: [{ runs: [{ text, size: 12 }] }] },
});

/** A connector between two boxes by their words, its box in inches; a right side to a left one when no sites are given. */
export const joined = (
  from: string | undefined,
  to: string | undefined,
  [x, y, w, h]: readonly [number, number, number, number],
  more: Partial<Omit<Connector, "kind" | "box" | "from" | "to">> = {},
): GPiece => ({
  kind: "connector",
  name: `Arrow ${from ?? ""} ${to ?? ""}`,
  box: box(x, y, w, h),
  ...(from === undefined ? {} : { from }),
  ...(to === undefined ? {} : { to }),
  ...more,
});

/** A small text box beside a connector. */
export const beside = (text: string, x: number, y: number): GPiece => ({
  kind: "shape",
  name: `Label ${text}`,
  textBox: true,
  box: box(x, y, 0.5, 0.3),
  body: { paras: [{ runs: [{ text, size: 11 }] }] },
});

/** The chart as slide 1 of a deck, opened in its folder; the deck's path. */
export async function chartOpened(pieces: readonly GPiece[]): Promise<string> {
  const file = written(
    "flow chart.pptx",
    smallDeck("Felt steps", [{ layout: "Title Only", pieces: [titleOf("Felt steps"), ...pieces] }]),
  );
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

const found = (text: string, find: RegExp): string => text.split("\n").find((l) => find.test(l)) ?? "";
/** The anchor of slide 1's first line that `find` matches, in braces. */
export const anchorAt = (file: string, find: RegExp): string =>
  /^\{[a-z0-9]+\}/u.exec(found(readFileSync(slidePath(file, 1), "utf8"), find))?.[0] ?? "";
/** Slide 1's first line that `find` matches, as the file read anew shows it, its anchor taken off. */
export const lineIn = async (file: string, find: RegExp): Promise<string> =>
  found(await reread(file, 1), find).replace(/^\{[a-z0-9]+\} /u, "");

/** The connectors' XML in slide 1, in order. */
export const connectorsIn = (file: string): string[] =>
  deckPart(file, "/ppt/slides/slide1.xml").match(/<p:cxnSp>[^]*?<\/p:cxnSp>/gu) ?? [];
