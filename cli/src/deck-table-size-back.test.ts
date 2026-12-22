// A table's size put-back ⚑ deleted together with the `text N pt` fact that made it puts the table back to its
// class's size, as deleting the ⚑ alone does: taking the fact off sets no other size.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The run sizes of slide `n`'s table in the saved file, in hundredths of a point. */
function sizes(file: string, n: number): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const table = /<a:tbl>.*?<\/a:tbl>/su.exec(xml)?.[0] ?? "";
  return [...new Set([...table.matchAll(/ sz="(\d+)"/gu)].map((m) => m[1] ?? ""))].sort();
}

const table = (layout: string, title: string, rows: readonly string[]): string =>
  [`# slide · layout "${layout}"`, `title: ${title}`, "content: table", ...rows.map((r) => `  ${r}`), ""].join("\n");

it("puts a table back to its class's size where its size ⚑ and its text fact are deleted together", async () => {
  const file = written("Wicks.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const folder = `${file}.ao`;
  const layout = /^- "([^"]+)": title, content · /mu.exec(readFileSync(join(folder, "theme.md"), "utf8"))?.[1] ?? "";
  writeFileSync(join(folder, "slides/01a.md"), table(layout, "Wicks by depot", ["| Depot | Wicks |", "| Upper | 41 |"]));
  writeFileSync(join(folder, "slides/01b.md"), table(layout, "Barges by month", ["| Month | Barges |", "| Thaw | 6 |"]));
  writeFileSync(join(folder, "slides/01c.md"), table(layout, "Firings by week", ["| Week | Firings |", "| First | 14 |"]));
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 4);
  const set = readFileSync(path, "utf8").replace(/^(\{[a-z0-9]+\} content · table 2 × 2 · [^\n]*?)( · widths)/mu, "$1 · text 16 pt$2");
  expect(set).toContain(" · text 16 pt · widths");
  writeFileSync(path, set);
  expect((await ao("save", file)).exit).toBeLessThanOrEqual(1);
  expect(sizes(file, 4)).toEqual(["1600"]);
  const flagged = readFileSync(path, "utf8");
  expect(flagged).toMatch(/⚑ 16 pt where the deck's other tables are 18 pt \(delete this line to put it back\)$/mu);
  writeFileSync(
    path,
    flagged
      .split("\n")
      .filter((l) => !l.includes("⚑ 16 pt where the deck's other tables"))
      .map((l) => l.replace(" · text 16 pt", ""))
      .join("\n"),
  );
  const s = await ao("save", file);
  expect({ back: s.text.includes("put back to 18 pt"), sizes: sizes(file, 4) }).toEqual({ back: true, sizes: ["1800"] });
});
