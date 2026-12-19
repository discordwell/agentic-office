// A table's row written at the left edge, under the table's rows, is a row of that table: the folder's rows sit two
// spaces in, and a line of that form at the edge has no other meaning. So alt text set in the same edit, on the line
// under it, is the table's and is written with the row, never lost beside a refused line.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("takes a row written at the left edge under a table as its row, and the alt text set beside it", async () => {
  const file = written("Plover.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      '# slide · layout "Title and Content"',
      "title: Three kilns compared",
      "content:",
      "  table",
      "  | Kiln | Firings | Cost |",
      "  | Plover | 14 | 310 |",
      "  | Tansy | 9 | 220 |",
      "",
    ].join("\n"),
  );
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8")
    .replace(/^ {2}alt: $/mu, "  alt: Firings and cost of each kiln")
    .replace(/^( {2}\| \{[a-z0-9]+\} Tansy .*)$/mu, "$1\n| Wrenna | 6 | 150 |");
  writeFileSync(path, text);
  const save = await ao("save", file);
  const now = await reread(file, 2);
  expect({
    exit: save.exit,
    row: /^ {2}\| \{[a-z0-9]+\} Wrenna \| \{[a-z0-9]+\} 6 \| \{[a-z0-9]+\} 150 \|$/mu.test(now),
    alt: now.match(/^ {2}alt: .*$/gmu),
  }).toEqual({ exit: 0, row: true, alt: ["  alt: Firings and cost of each kiln"] });
});

it("refuses a row with no table above it, naming the indent and the table line it needs", async () => {
  const file = written("Plover again.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      '# slide · layout "Title Only"',
      "title: Kiln costs",
      "text box · x 1.00 y 2.00 w 6.00 h 1.00: Costs per firing",
      "",
    ].join("\n"),
  );
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  const path = slidePath(file, 2);
  const row = "| Plover | 14 | 310 |\nnotes {";
  writeFileSync(path, readFileSync(path, "utf8").replace(/^notes \{/mu, row));
  const save = await ao("save", file);
  expect(save.text).toContain(
    "is a table's row with no table above it: a row goes under its table's line, two spaces in, and a new table starts with a `table` line",
  );
});
