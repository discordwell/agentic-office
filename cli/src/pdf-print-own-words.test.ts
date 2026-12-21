// The ⚑ on a printed note that runs down beside the next row. Words that run over two lines are the note's own on both,
// and so is a line that carries on their sentence: no ⚑. Where the next row is another's, the ⚑ names first what
// keeps the note's words, the height of its page where they stand beside no row, and leaves the words a person gave.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const lines = (top: number, size: number, pitch: number, rows: readonly string[]): Uint8Array =>
  letterPage(rows.map((r, i) => `0 g BT /F1 ${size} Tf 64 ${top - pitch * i} Td (${r}) Tj ET`));
/** A paragraph half the page wide: its second line starts with a year and holds the end of the first's sentence. */
const REPORT = lines(700, 9.5, 11.5, [
  "What the ferry took in fares rose to 52 thousand crowns in",
  "2033, more than in any year since the war. The year before it",
  "was 41 thousand, and it had stood still for six years.",
]);
/** `n` rows of a list from the baseline `top` down, each a thing of its own, half the way across the page. */
const rows = (top: number, n: number): Uint8Array =>
  lines(
    top,
    11,
    14,
    Array.from(
      { length: n },
      (_, i) =>
        `${i === 1 ? "Tar and brushes" : "Twine and lamps"} from the chandler by the lower quay, in spring  ${40 + i}`,
    ),
  );
const LONG =
  "The book has 49 thousand for that year, so say which of the two the owners are to use before they vote on the new boat.";

/** The page opened, and saved with a note: the receipt's line for it. */
async function noted(bytes: Uint8Array, note: string): Promise<{ file: string; line: string }> {
  const file = written("Crossing.pdf", bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [note]);
  return { file, line: await saved(file) };
}
async function saved(file: string): Promise<string> {
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  return r.text.split("\n").find((l) => l.startsWith("notes.md")) ?? r.text;
}
/** Writes `to` for `from` in the folder's notes.md, `from` to the end of its line. */
function rewrite(file: string, from: RegExp, to: string): void {
  const notes = join(`${file}.ao`, "notes.md");
  const was = readFileSync(notes, "utf8");
  expect(was).toMatch(from);
  writeFileSync(notes, was.replace(from, () => to));
}

describe("a printed note of two lines or more beside lines of text", () => {
  it("raises no ⚑ where the words it marks run over both lines", async () => {
    const { file, line } = await noted(
      REPORT,
      `printed on page 1 "52 thousand crowns in 2033": ${LONG}`,
    );
    expect(line).toMatch(/ on [2-5] lines/u);
    expect(line).not.toContain("⚑");
    // Nor where its text is changed later.
    rewrite(file, /The book has 49 thousand/u, "The day book has 49 thousand");
    const again = await saved(file);
    expect(again).toMatch(/ on [2-5] lines/u);
    expect(again).not.toContain("⚑");
  });

  it("raises no ⚑ beside a line that carries on the sentence it marks and starts with a figure", async () => {
    const { line } = await noted(REPORT, `printed on page 1 "What the ferry took": ${LONG}`);
    expect(line).toMatch(/ on [2-5] lines/u);
    expect(line).not.toContain("⚑");
  });

  it("is told first, beside another row, the height of its page where its whole text stands beside none", async () => {
    const { file, line } = await noted(
      rows(700, 6),
      `printed in green on page 1 "Tar and brushes": ${LONG}`,
    );
    const flag = /⚑ it runs past its row.*/u.exec(line)?.[0] ?? "";
    const place = /its whole text stands beside no row at `(printed in green on page 1, \d+% down:) \.\.\.`/u;
    const start = place.exec(flag)?.[1] ?? "";
    expect(start, line).not.toBe("");
    expect(flag.search(place)).toBeLessThan(flag.indexOf("shorten"));
    expect(flag).toContain("words the request gave stay as they are");

    rewrite(file, /^\{.*Tar and brushes.*$/mu, `${start} Tar and brushes: ${LONG}`);
    const next = await saved(file);
    expect(next).not.toContain("⚑");
    // Over the first row, whose baseline is at 700, or under the last, whose is at 630.
    const [, foot = 0, , head = 0] =
      printedNotes(file).find((n) => n.text === `Tar and brushes: ${LONG}`)?.rect ?? [];
    expect(head > 0 && (foot >= 708 || head <= 628)).toBe(true);
  });

  it("is told first, outside a room too small for it, to stand at words with room beside them", async () => {
    const rule = (d: string): string => `0 G 1 w ${d} S`;
    const plan = letterPage([
      ...[60, 150, 240].map((x) => rule(`${x} 500 90 60 re`)),
      ...["Drying", "Net loft", "Paint"].map(
        (name, i) => `0 g BT /F1 7 Tf ${70 + 90 * i} 530 Td (${name}) Tj ET`,
      ),
    ]);
    const { line } = await noted(plan, `printed on page 1 "Net loft": ${LONG} ${LONG}`);
    const flag = /⚑ it is [\d.]+ in from what it marks, outside its box.*/u.exec(line)?.[0] ?? "";
    expect(flag, line).toContain("say it at words with room beside them");
    expect(flag).toContain("words the request gave stay as they are");
    expect(flag.indexOf("say it at words")).toBeLessThan(flag.indexOf("shorten it to"));
  });

  it("is offered an icon with its whole text on a page with rows at every height", async () => {
    const { line } = await noted(rows(760, 53), `printed on page 1 "Tar and brushes": ${LONG}`);
    const flag = /⚑ it runs past its row.*/u.exec(line)?.[0] ?? line;
    expect(flag).not.toContain("% down");
    expect(flag).toMatch(/an icon whose whole text opens on screen; words the request gave stay/u);
  });
});
