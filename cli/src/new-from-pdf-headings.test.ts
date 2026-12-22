// ao new <file.docx> --from <file.pdf> where no tag or bookmark says what is a heading: the title is found under a
// letterhead's line, a line under the title takes no level from the headings, and a line in bold or italics that heads
// nothing is text. Drawn by hand.
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { bodyLines, removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);
const MS = 120_000;

const TEXT = [
  "The path was walked on four mornings and each gate was opened and shut again,",
  "with a note of the hinges, the latch and the state of the ground on both sides.",
];

/** What stands on the page from its top: a line's words and their type, or "text", a paragraph of two lines. */
type Line = readonly [string, string] | "text";

/** A Word file's title, subtitle and headings, and its other lines, each with its rank before it, as body.md has them. */
async function ranked(page: readonly Line[]): Promise<string[]> {
  let down = 60;
  const ops = page.flatMap((line) => {
    down += 16;
    if (line !== "text") return [words(72, (down += 8), line[1], line[0])];
    down += 14;
    return TEXT.map((t, k) => words(72, down - 14 + 14 * k, t, "F 11"));
  });
  const pdf = written("gates.pdf", drawnPdf([ops]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return bodyLines(docx)
    .filter((l) => l !== "" && !l.includes("\u27e6"))
    .map((l) => l.replace(/^\{\w+\} /u, "").replace(/^\[(Title|Subtitle)?[^\]]*\] /u, (_, rank: string | undefined) => (rank === undefined ? "" : `${rank}: `)))
    .map((l) => (l.startsWith("The path was walked") ? "text" : l));
}

describe("ao new --from: what the headings are", () => {
  it("a line under the title, set as none of them, takes no level from them, and a slanted last line is text", async () => {
    const got = await ranked([
      ["B 22", "The gates in spring"],
      ["B 13", "Those who walk the path"],
      ["F 11", "Walked from the 4th to the 7th of May"],
      ["B 15", "In short"],
      "text",
      ["B 15", "Gate by gate"],
      ["B 12.5", "The first gate"],
      "text",
      ["B 12.5", "The gate by the ford"],
      "text",
      ["I 11", "Walked and written down by two of us"],
    ]);
    expect(got).toEqual([
      "Title: The gates in spring",
      "Subtitle: Those who walk the path",
      "Walked from the 4th to the 7th of May",
      "# In short",
      "text",
      "# Gate by gate",
      "## The first gate",
      "text",
      "## The gate by the ford",
      "text",
      "*Walked and written down by two of us*",
    ]);
  }, MS);

  it("a line over the title leaves it the title and the headings their levels", async () => {
    const got = await ranked([
      ["F 9", "Those who walk the path, at the mill"],
      ["F 24", "The gates in spring"],
      ["B 15", "In short"],
      "text",
      ["B 12.5", "The first gate"],
      "text",
    ]);
    expect(got).toEqual(["Those who walk the path, at the mill", "Title: The gates in spring", "# In short", "text", "## The first gate", "text"]);
  }, MS);

  it("a heading under the title with text of its own stays a heading, smaller than the next or not", async () => {
    const got = await ranked([["B 22", "The gates in spring"], ["B 12.5", "In short"], "text", "text", "text", ["B 15", "Gate by gate"], "text"]);
    expect(got).toEqual(["Title: The gates in spring", "## In short", "text", "text", "text", "# Gate by gate", "text"]);
  }, MS);

  it("one heading alone under another line is a heading, not the title", async () => {
    const got = await ranked([["F 9", "Those who walk the path, at the mill"], ["B 14", "Gate by gate"], "text", "text"]);
    expect(got).toEqual(["Those who walk the path, at the mill", "# Gate by gate", "text", "text"]);
  }, MS);
});
