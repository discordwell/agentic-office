// A date a save writes in many places, which the file gives nowhere, is one thing to check: the receipt gives it once,
// with how many places hold it and the first of them, in a Word file and in a workbook alike; a date written in
// one place keeps its line, and so does another date beside it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The receipt's lines under its dates heading. */
function datesSaid(receipt: string): string[] {
  const lines = receipt.split("\n");
  const at = lines.findIndex((l) => l.startsWith("Dates this save wrote that the file gives nowhere"));
  const end = lines.findIndex((l, i) => i > at && !l.startsWith("- "));
  return at < 0 ? [] : lines.slice(at + 1, end < 0 ? undefined : end);
}

const TOOLS = ["hoe", "rake", "spade", "fork", "dibber", "trowel", "sieve"];

it("gives a date a Word save wrote on seven lines once, with its count and first lines", async () => {
  const file = wordFile(
    "Tool loans.docx",
    TOOLS.map((t) => `<w:p><w:r><w:t>The ${t} is due back soon.</w:t></w:r></w:p>`).join(""),
  );
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) =>
      l.includes("dibber")
        ? l.replace("back soon", "back on 6 May 2031, not 9 June 2031")
        : l.replace("back soon", "back on 6 May 2031"),
    ),
  );
  const line = (tool: string): number =>
    bodyLines(file).findIndex((l) => l.includes(`The ${tool} is`)) + 1;
  const [hoe, rake, spade, dibber] = [line("hoe"), line("rake"), line("spade"), line("dibber")];
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(datesSaid(saved.text)).toEqual([
    `- "6 May 2031" in 7 places: body.md lines ${hoe}, ${rake}, ${spade} and 4 more`,
    `- body.md line ${dibber}: "9 June 2031"`,
  ]);
});

it("counts a date typed over in a pending change once, not again for the line that tells of the change", async () => {
  const file = wordFile(
    "Tool loans.docx",
    "<w:p><w:r><w:t>The hoe is due back soon.</w:t></w:r></w:p>",
  );
  expect((await runAo(["open", file, "--track"], NO_RENDERER)).exit).toBe(0);
  const write = async (from: string, to: string): Promise<string> => {
    // Every line with the words, as sed changes them: the one that tells of the change too.
    editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
    return (await runAo(["save", file], NO_RENDERER)).text;
  };
  await write("soon", "on Tuesday 6 May 2031");
  const again = await write("Tuesday 6 May 2031", "Monday 13 May 2031");
  const at = `body.md line ${bodyLines(file).findIndex((l) => l.includes("The hoe is")) + 1}`;
  expect(datesSaid(again)).toEqual([`- ${at}: "13 May 2031"`]);
  expect(again).toContain(`"Monday 13 May 2031" (${at}), but 13 May 2031 is a Tuesday.`);
});

it("gives a date a workbook's save wrote in cells apart once, and in a run of cells as each cell's", async () => {
  const file = bookFile("Tool loans.xlsx", [new XSheet("Loans")]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Loans.md");
  const cells = ["A1: Due 6 May 2031", "C3: Due 6 May 2031"];
  const run = [6, 7, 8].map((row) => `E${row}: Back by 9 June 2031`);
  writeFileSync(path, `${[...cells, ...run].join("\n")}\n${readFileSync(path, "utf8")}`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(datesSaid(saved.text)).toEqual([
    '- "6 May 2031" in 2 places: Loans!A1, Loans!C3',
    '- Loans!E6:E8: 3 cells of text, not dates, each "9 June 2031"',
  ]);
});
