// A table's columns reordered by moving each row's anchored cells: no save moves a column, so each such row is named
// not written, with the form that reorders them, and the receipt never says there is nothing to write. Keeping each
// anchor in its place and writing the wanted column's words there writes the new order.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Each `| … |` row line with its cells after the first in the reverse order, by `swap`. */
const rows = (text: string, swap: (cells: string[]) => string[]): string =>
  text
    .split("\n")
    .map((l) => {
      if (!l.startsWith("  | ")) return l;
      const cells = l.trim().slice(2, -2).split(" | ");
      return `  | ${swap(cells).join(" | ")} |`;
    })
    .join("\n");

it("names columns reordered by moving cells as not written, with the form that writes them", async () => {
  const file = written("Skiff tiers.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      '# slide · layout "Title and Content"',
      "title: Skiff tiers",
      "content:",
      "  table",
      "    | what | Skiff | Dory | Punt |",
      "    | seats | 1 | 4 | 12 |",
      "    | oars | 2 | 6 | 20 |",
      "",
    ].join("\n"),
  );
  await ao("save", file);
  const path = slidePath(file, 2);
  const before = readFileSync(file);
  const opened = readFileSync(path, "utf8");
  // Each row's anchored cells after the first, moved into the reverse order.
  writeFileSync(path, rows(opened, ([a = "", ...rest]) => [a, ...rest.reverse()]));
  const out = (await ao("save", file)).text;
  expect(out).not.toContain("Nothing to write");
  const named = out.split("\n").filter((l) => l.includes("stand in another order than its columns"));
  // The three rows are refused for one reason, so they are one entry.
  expect(named).toHaveLength(1);
  expect(named[0]).toMatch(/ lines \d+, \d+ and \d+: not written: /u);
  expect(named[0]).toContain("keep each cell's anchor in its place and write there the words");
  expect(readFileSync(file).equals(before)).toBe(true);
  // The form named: anchors in their places, the words of the reversed columns in them.
  const words = (cell: string): string => cell.replace(/^\{[a-z0-9]+\} /u, "");
  const anchor = (cell: string): string => /^\{[a-z0-9]+\} /u.exec(cell)?.[0] ?? "";
  writeFileSync(
    path,
    rows(opened, (cells) => {
      const turned = [cells[0] ?? "", ...cells.slice(1).reverse()];
      return cells.map((x, k) => `${anchor(x)}${words(turned[k] ?? "")}`);
    }),
  );
  const second = (await ao("save", file)).text;
  expect(second).toMatch(/^Saved /u);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\| \{[a-z0-9]+\} what \| \{[a-z0-9]+\} Punt \| \{[a-z0-9]+\} Dory \| \{[a-z0-9]+\} Skiff \|/u);
});
