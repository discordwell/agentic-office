// A page file's head names the number the page prints at its foot, "printed "2-1"", where the file gives no page
// labels, so a page asked for by its printed number is found by its head, not by reading every page.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pages } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

const NUMBERS = ["1-1", "1-2", "2-1"];

it("names in each page file's head the section and page number the page prints", async () => {
  const file = written(
    "Lockgates.pdf",
    pages(
      NUMBERS.map((n, k) =>
        [
          `0 g BT /F1 11 Tf 72 700 Td (The keeper opens gate ${k + 1} at high water.) Tj ET`,
          "0 g BT /F1 11 Tf 72 684 Td (Each gate is greased in the first week of the month.) Tj ET",
          `0 g BT /F1 9 Tf 300 40 Td (${n}) Tj ET`,
        ].join("\n"),
      ),
    ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const heads = NUMBERS.map(
    (_, k) => readFileSync(join(`${file}.ao`, "pages", `0${k + 1}.md`), "utf8").split("\n")[0],
  );
  expect(heads).toEqual(
    NUMBERS.map((n, k) => `# Page ${k + 1} of 3 of Lockgates.pdf, printed "${n}", read only`),
  );
});

it("names both numbers of a sheet that prints two pages side by side", async () => {
  const half = (x: number, words: string, n: string): string =>
    [
      `0 g BT /F1 11 Tf ${x} 700 Td (${words}) Tj ET`,
      `0 g BT /F1 11 Tf ${x} 684 Td (The lock is swept each Friday.) Tj ET`,
      `0 g BT /F1 9 Tf ${x + 100} 40 Td (${n}) Tj ET`,
    ].join("\n");
  const file = written(
    "Lockgates sheet.pdf",
    pages([
      [half(40, "The keeper opens gate 4.", "4"), half(340, "Gate 13 stays shut.", "13")].join("\n"),
    ]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const head = readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8").split("\n")[0];
  expect(head).toBe('# Page 1 of 1 of Lockgates sheet.pdf, printed "4" and "13", read only');
});
