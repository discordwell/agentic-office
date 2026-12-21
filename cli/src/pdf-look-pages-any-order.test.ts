// ao look draws the pages asked for in the file's order, each once, and its first line names them so, whatever order
// they are asked in.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pages } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

it.each([
  ["3,1", "Pages 1 and 3 of the 4 pages of Whetstone.pdf"],
  ["4,2,2,1", "Pages 1, 2 and 4 of the 4 pages of Whetstone.pdf"],
  ["2,2", "Page 2 of the 4 pages of Whetstone.pdf"],
])("names pages asked for as %s in the order it draws them", async (asked, head) => {
  const file = written(
    "Whetstone.pdf",
    pages(
      [1, 2, 3, 4].map((n) => `0 g BT /F1 11 Tf 72 700 Td (Blade ${n} is ground in March.) Tj ET`),
    ),
  );
  const said = await runAo(["look", file, "--pages", asked], {});
  expect({ exit: said.exit, starts: said.text.startsWith(head) }, said.text).toEqual({
    exit: 0,
    starts: true,
  });
  const drawn = [...said.text.matchAll(/page-0(\d)\.png/gu)].map((m) => Number(m[1]));
  expect(drawn).toEqual([...new Set(asked.split(",").map(Number))].sort((a, b) => a - b));
});
