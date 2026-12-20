// How a workbook save says a sheet prints and how wide its columns end: a new sheet's set-up, which no line asked
// for, comes with its scale and why it was set; a width the save's own `widths` line set is the one the receipt's
// cut-off and widening facts are judged against; a sheet the save wrote that now prints on more pages, across or
// down, is said, with what sets its width.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile, shortColumn } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const append = (file: string, path: string, lines: string): void =>
  writeFileSync(at(file, path), `${readFileSync(at(file, path), "utf8").trimEnd()}\n${lines}\n`);

describe("a workbook save's print and width facts", () => {
  it("says the scale a new sheet prints at, and that the save set it up and why", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    append(file, "book.md", "Wide");
    writeFileSync(at(file, "sheets/Wide.md"), "A1:Z1: 123456789\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/Wide prints about \d+ pages? wide and \d+ tall at about \d+%/u);
    expect(saved.text).toMatch(/This save set it up as for every new sheet/u);
  });

  it("says with pages that print nothing which rows a deletion takes out of print", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    append(file, "book.md", "Tally");
    writeFileSync(
      at(file, "sheets/Tally.md"),
      'A1: Weight\nB1: Doubled\nA2: 4\nB2:B400: =IF(A2="","",A2*2)\n',
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const line = saved.text.split("\n").find((l) => l.includes("Tally prints")) ?? "";
    expect(line).toMatch(/pages 2 to \d+ of \d+ down print nothing[^:]*: rows 3 to 400 show nothing/u);
    expect(line).toContain(
      "; if nothing in them is needed, `delete rows 3 to 400` in the sheet's file takes those pages out, and a table there ends at its used rows",
    );
    expect(line).toContain("change that set-up on the sheet's line in book.md");
  });

  it("judges cut-off text against the width the save's own widths line set", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    append(file, "sheets/Items.md", "A9: A note longer than any column here holds in print\nB9: x");
    const looks = readFileSync(at(file, "format.md"), "utf8");
    writeFileSync(
      at(file, "format.md"),
      /^## Items$/mu.test(looks)
        ? looks.replace(/^## Items$/mu, "## Items\nwidths: A 70")
        : `${looks.trimEnd()}\n## Items\nwidths: A 70\n`,
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toMatch(/A9 shows about/u);
    expect(saved.text).not.toMatch(/column A widened from [\d.]+ to (?!70\b)/u);
  });

  it("says a sheet it wrote now prints more pages across, and the text that sets the width", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    // Under the table, nothing to its right: the line runs on across the empty columns and widens the print.
    append(
      file,
      "sheets/Items.md",
      `C8: ${"a log line that runs on well past the table ".repeat(8)}`,
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(
      /^- Items prints about [2-9] pages wide .*C8's text runs to column [A-Z]+ and sets the printed width.*; before this save, 1 wide and 1 tall$/mu,
    );
  });

  it("says a sheet it wrote now prints on more pages down, when a wrap makes a row taller", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    // Row 40 ends the first page's worth of rows; B40 holds a value, so A40's long text is cut off at the column's edge
    // on the first save and stays on one line.
    append(file, "sheets/Items.md", `A40: ${"a note on how the units were counted ".repeat(40)}\nB40: 4`);
    const first = await runAo(["save", file], NO_RENDERER);
    expect(first.exit).toBe(0);
    append(file, "format.md", "A40: wrap");
    const wrapped = await runAo(["save", file], NO_RENDERER);
    expect(wrapped.exit).toBe(0);
    expect(wrapped.text).toMatch(/^- Items prints about 1 page wide and [2-9] tall .*; before this save, 1 wide and 1 tall$/mu);
  });
});
