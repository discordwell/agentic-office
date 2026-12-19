// A chart's piece line quotes its title, and a title edited there is written as one edited on its `title:` line;
// the kind of chart it names changes on no save, so a kind edited there is named on its line and not taken as held.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const HEAD = /^\{[a-z0-9]+\} content · chart, /u;

/** The line number of the chart's piece line in slide 2's file. */
const headLine = (file: string): number =>
  readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .findIndex((l) => HEAD.test(l)) + 1;

/** A deck whose second slide holds a column chart titled "Wrens Seen By Week". */
async function deck(): Promise<string> {
  const file = written("Thicket counts.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Thicket counts",
      "content: chart column",
      "  title: Wrens Seen By Week",
      "  categories: Week 1 · Week 2 · Week 3",
      '  series "Wrens": 4 · 9 · 13',
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(
    /^\{[a-z0-9]+\} content · chart, clustered column, "Wrens Seen By Week", 1 series × 3 categories · /mu,
  );
  return file;
}

it("writes a chart's title edited in the quotes of its piece line", async () => {
  const file = await deck();
  edit(file, 2, HEAD, (l) => l.replace('"Wrens Seen By Week"', '"Wrens seen by week"'));
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/^Nothing to write/u);
  expect(s.exit).toBe(0);
  expect(await reread(file, 2)).toMatch(/^ {2}title: Wrens seen by week$/mu);
});

it("names a chart's kind edited on its piece line, which no save changes", async () => {
  const file = await deck();
  edit(file, 2, HEAD, (l) => l.replace("chart, clustered column,", "chart, line,"));
  const at = `line ${headLine(file)}: not written: `;
  const s = await ao("save", file);
  expect(s.text.split("\n").filter((l) => l.includes(at))).toEqual([
    expect.stringMatching(/make a new chart/u),
  ]);
  expect(s.exit).toBe(1);
  expect(await reread(file, 2)).toMatch(/· chart, clustered column, "Wrens Seen By Week", /u);
});

it("names a title written one way in the quotes and another on its `title:` line", async () => {
  const file = await deck();
  edit(file, 2, HEAD, (l) => l.replace('"Wrens Seen By Week"', '"Wrens by week"'));
  edit(file, 2, /^ {2}title: /u, () => "  title: Wrens counted weekly");
  const at = `line ${headLine(file)}: not written: `;
  const s = await ao("save", file);
  expect(s.text.split("\n").filter((l) => l.includes(at))).toEqual([
    expect.stringMatching(/write it once, on its `title:` line/u),
  ]);
  expect(await reread(file, 2)).toMatch(/^ {2}title: Wrens counted weekly$/mu);
});
