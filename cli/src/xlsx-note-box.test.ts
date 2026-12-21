// The box Excel draws a cell's note in holds the note's words: Excel does not grow it, so a long note in a box of the
// usual size, two columns by about four rows, is cut off. Read from the saved file's shape, x:Anchor, whose eight
// numbers are the box's top left and bottom right corners, each a column or a row from 0 and the pixels past it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LONG =
  "The owner rang to say the pair may stay two nights longer than booked, which would make eight nights in all. Do not bill the extra nights until that is confirmed by email, and check that the seventh run is free on both of them before saying yes.";

/** Each note's box in a saved sheet: its anchor, and its width and height in pixels, columns `width` characters wide. */
async function boxes(notes: readonly (readonly [cell: string, words: string])[], width?: number) {
  const file = bookFile("Boarders.xlsx", [new XSheet("Hutches")]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  // The widths in a save of their own: a save writes its notes before its widths.
  if (width !== undefined) {
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\nwidths: A:H ${width}\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  }
  const lines = notes.flatMap(([cell, words]) => [`${cell}: 4`, `  note on ${cell} by Agent: ${words}`]);
  writeFileSync(join(`${file}.ao`, "sheets", "Hutches.md"), `${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the saved workbook does not open");
  const vml = packageParts(opened.doc).find((p) => p.name.endsWith(".vml"));
  const drawn = vml === undefined ? undefined : partBytes(opened.doc, vml.name);
  const text = drawn?.ok === true ? new TextDecoder().decode(drawn.bytes) : "";
  // A column of Excel's own width is 64 pixels wide, one written as w by ECMA-376 part 1, 18.3.1.13's formula, 7 to a
  // digit; a row of its own height is 20.
  const col = width === undefined ? 64 : Math.trunc(((256 * width + 18) / 256) * 7);
  return [...text.matchAll(/<x:Anchor>([^<]*)</gu)].map((m) => {
    const anchor = (m[1] ?? "").split(",").map(Number);
    const [c0 = 0, x0 = 0, r0 = 0, y0 = 0, c1 = 0, x1 = 0, r1 = 0, y1 = 0] = anchor;
    return { anchor, wide: (c1 - c0) * col + x1 - x0, tall: (r1 - r0) * 20 + y1 - y0 };
  });
}

/** The lines of 14 pixels that words of 5 pixels a character take in a box, its margins off: the least they need. */
const least = (words: string, wide: number): number => Math.ceil((words.length * 5) / (wide - 10)) * 14;

describe("a cell note's box", () => {
  it("is Excel's usual one for a short note", async () => {
    const [box] = await boxes([["B2", "Ask first."]]);
    expect(box?.anchor).toEqual([2, 15, 0, 10, 4, 15, 4, 4]);
  });

  it("is as tall as a long note's words need, and no taller than twice that", async () => {
    const [short, long] = await boxes([["B2", "Ask first."], ["B9", LONG]]);
    expect(short?.anchor).toEqual([2, 15, 0, 10, 4, 15, 4, 4]);
    expect(long?.tall).toBeGreaterThanOrEqual(least(LONG, long?.wide ?? 0));
    expect(long?.tall).toBeLessThanOrEqual(2 * least(LONG, long?.wide ?? 0));
    expect(long?.wide).toBeGreaterThanOrEqual(230);
  });

  it("is no narrower where the columns beside it are narrow", async () => {
    const [box] = await boxes([["B4", "Two of them share one run while the roof is mended."]], 3);
    expect(box?.wide).toBeGreaterThanOrEqual(110);
    expect(box?.wide).toBeLessThanOrEqual(150);
    expect(box?.tall).toBeGreaterThanOrEqual(least("Two of them share one run while the roof is mended.", box?.wide ?? 0));
  });
});
