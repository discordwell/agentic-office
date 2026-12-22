// A chart has one line of each thing it sets. Of two that say otherwise the last is read, and the answer names the one
// that is not, on a new chart and on one that stands.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const read = (line: number, key: string, by: number): string =>
  `line ${line}: a chart has one \`${key}\` line, and line ${by} is another: that one is read, this one is not written`;

it("names each line of a chart that a second one takes the place of", async () => {
  const file = written("Oars.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = [
    '# slide · layout "Title and Content"',
    "title: Oars by month",
    "content: chart column",
    "  categories: May · June",
    '  series "Oars": 1200 · 1450',
    "  number format: #,##0",
    "  number format: 0.0",
    "  legend: none",
    "  legend: bottom",
    "  value axis: 0 to auto",
    "  value axis: 0 to auto",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
  const made = await ao("save", file);
  expect(made.exit).toBe(0);
  expect(made.text).toContain(`- slides/01a.md ${read(6, "number format:", 7)}\n- slides/01a.md ${read(8, "legend:", 9)}\n`);
  // Two that say the same leave nothing out.
  expect(made.text).not.toContain("one `value axis:` line");
  const path = slidePath(file, 2);
  expect(readFileSync(path, "utf8")).toMatch(/^ {2}number format: 0\.0$/mu);
  edit(file, 2, /^ *number format:/u, (l) => `${l}\n  number format: 0.00`);
  const n = readFileSync(path, "utf8").split("\n").findIndex((l) => l.includes("number format:")) + 1;
  const changed = await ao("save", file);
  expect(changed.exit).toBe(0);
  expect(changed.text).toContain(read(n, "number format:", n + 1));
  expect(readFileSync(path, "utf8").match(/number format: .*/gu)).toEqual(["number format: 0.00"]);
});
