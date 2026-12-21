// A printed note refused for want of room beside what it marks is offered the place on its page that has room: the line
// `printed on page 1, 55% down:`, which the next save prints with the note's whole text. A page with room nowhere
// offers none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const NOTE = "Bellrope was replaced in April; the old one is kept in the lower cupboard for the parade.";
/** Lines 12 pt apart from `foot` up to y 740 that run from x 20 to about 558, the one at y 640 starting "Bellrope". */
const packed = (foot: number): Uint8Array =>
  letterPage(
    Array.from({ length: Math.floor((740 - foot) / 12) + 1 }, (_, k) => 740 - 12 * k).map(
      (y) =>
        `0 g BT /F1 10 Tf 20 ${y} Td (${y === 644 ? `Bellrope${"W".repeat(52)}` : "W".repeat(57)}) Tj ET`,
    ),
  );

async function refusal(bytes: Uint8Array, line: string): Promise<{ file: string; why: string }> {
  const file = written("Signals.pdf", bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [line]);
  const said = (await runAo(["save", file], {})).text;
  expect(printedNotes(file)).toEqual([]);
  return { file, why: said.split("\n").find((l) => l.includes("no room")) ?? "" };
}

/** The start of the line a refusal offers for the note at a height of its page. */
const offered = (why: string): string | undefined =>
  /`(printed[^`]* on page \d+, \d+% down:)/u.exec(why)?.[1];

/** Writes `to` in place of the refused line and saves: the printed notes the file then holds. */
async function next(
  file: string,
  from: string,
  to: string,
): Promise<ReturnType<typeof printedNotes>> {
  const notes = join(`${file}.ao`, "notes.md");
  writeFileSync(notes, readFileSync(notes, "utf8").replace(from, to));
  expect((await runAo(["save", file], {})).text).not.toContain("Not written");
  return printedNotes(file);
}

describe("a printed note with no room beside what it marks", () => {
  it("is offered the height of its page that has room, which the next save prints whole", async () => {
    const line = `printed in green on page 1 "Bellrope": ${NOTE}`;
    const { file, why } = await refusal(packed(404), line);
    const spot = offered(why);
    expect(spot).toMatch(/^printed in green on page 1, \d+% down:$/u);
    // The ways it was offered before still stand.
    expect(why).toContain("an icon whose whole text opens on screen");

    const [n, ...more] = await next(file, line, `${spot} ${NOTE}`);
    expect(more).toEqual([]);
    expect(n?.text).toBe(NOTE);
    // Under the last line of text, whose baseline is at 404.
    expect(n?.rect[3]).toBeLessThan(404);
  });

  it("is offered no height of a page that has room at none", async () => {
    const { why } = await refusal(packed(20), `printed on page 1 "Bellrope": ${NOTE}`);
    expect(why).toContain("an icon whose whole text opens on screen");
    expect(offered(why)).toBeUndefined();
  });
});

describe("a printed highlight whose text has no room beside its words", () => {
  it("is offered the highlight and the height of its page that has room for its text", async () => {
    const line = `printed highlight in blue on page 1 "Bellrope": ${NOTE}`;
    const { file, why } = await refusal(packed(404), line);
    const spot = offered(why);
    expect(spot).toMatch(/^printed in blue on page 1, \d+% down:$/u);
    expect(why).toContain(`\`${spot} ${NOTE}\``);

    const both = `highlight in blue on page 1 "Bellrope": ${NOTE}\n${spot} ${NOTE}`;
    const [n, ...more] = await next(file, line, both);
    expect({ text: n?.text, more }).toEqual({ text: NOTE, more: [] });
    expect(readFileSync(file, "latin1")).toMatch(/\/Highlight\b/u);
  });
});
