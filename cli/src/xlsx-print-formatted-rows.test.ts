// Rows a save formats under a header, for the rows to come, print as pages that show nothing: the receipt offers no
// deletion of rows the same save formatted, and says that ao look draws none of those pages, as LibreOffice leaves
// out a page with no value or formula on it; the look's own note says it too. A sheet renamed in the same save is
// judged by its new name.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const UNDRAWN = "as LibreOffice leaves out a page with no value or formula on it";

/** A new workbook whose only sheet holds a header row, A1:B1. */
async function headed(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Combs.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "A1: Brood\nB1: Smokers\n");
  return file;
}

/** Adds the look lines under Sheet1's heading in format.md. */
function formatted(file: string, lines: string): void {
  const at = join(`${file}.ao`, "format.md");
  const text = readFileSync(at, "utf8").trimEnd();
  writeFileSync(at, `${/^## Sheet1$/mu.test(text) ? text : `${text}\n## Sheet1`}\n${lines}\n`);
}

/** The receipt's line on how `sheet` prints. */
const printing = (text: string, sheet: string): string =>
  text.split("\n").find((l) => l.startsWith(`- ${sheet} prints`)) ?? "";

describe("rows a save formats for the rows to come", () => {
  it("are kept, with no deletion offered, and the receipt says ao look draws none of their pages", async () => {
    const file = await headed();
    formatted(file, "A2:A400: number yyyy-mm-dd\nB2:B400: number #,##0.00");

    const saved = await runAo(["save", file], NO_RENDERER);

    expect(saved.exit).toBe(0);
    const line = printing(saved.text, "Sheet1");
    expect(line).toMatch(/pages 2 to (\d+) of \1 down print nothing: rows 2 to 400 show nothing/u);
    expect(line).not.toContain("delete rows");
    expect(line).toContain("; this save formatted rows 2 to 400 for the rows to come, so they stay");
    expect(line).toContain(`; ao look draws none of those pages, ${UNDRAWN}`);
  });

  it("are judged on the sheet's new name when the same save renames it", async () => {
    const file = await headed();
    const book = join(`${file}.ao`, "book.md");
    writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Sheet1\b/mu, "1. Logbook"));
    formatted(file, "A2:B400: number #,##0.00");

    const saved = await runAo(["save", file], NO_RENDERER);

    expect(saved.exit).toBe(0);
    const line = printing(saved.text, "Logbook");
    expect(line).toMatch(/rows 2 to 400 show nothing/u);
    expect(line).not.toContain("delete rows");
    expect(line).toContain("; this save formatted rows 2 to 400 for the rows to come, so they stay");
  });

  it("are named in the look's note as pages it does not draw", async () => {
    const file = await headed();
    formatted(file, "A2:B400: number #,##0.00");
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);

    const look = await runAo(["look", file], drawing([["Brood Smokers"]]));

    expect(look.exit).toBe(0);
    expect(look.text).toMatch(
      new RegExp(
        `^sheet "Sheet1" prints (\\d+) pages; pages 2 to \\1 hold no value, [^:]*, none of them drawn here, ${UNDRAWN}:`,
        "mu",
      ),
    );
  });
});
