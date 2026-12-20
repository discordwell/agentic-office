// A freeze a save sets that keeps more rows on screen than a laptop's Excel window shows gets a word in the receipt,
// with the freeze that keeps the header row alone: 33 frozen rows were taken without one, and the rows under them
// scarcely scroll into view.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Furrows": a header row, then 79 furrows and their tilth. */
function furrows(): XSheet {
  const s = new XSheet("Furrows");
  s.line(1, 1, [{ v: "Furrow" }, { v: "Tilth" }]);
  for (let r = 2; r <= 80; r++) s.line(r, 1, [{ v: `Furrow ${r - 1}` }, { v: r % 9 }]);
  return s;
}

/** The receipt of a save that freezes Furrows at `at`. */
async function frozenAt(at: string): Promise<string> {
  const file = bookFile("Furrows.xlsx", [furrows()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const book = join(`${file}.ao`, "book.md");
  const text = readFileSync(book, "utf8");
  expect(text).toMatch(/^1\. Furrows$/mu);
  writeFileSync(book, text.replace(/^1\. Furrows$/mu, `1. Furrows · frozen at ${at}`));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

describe("a freeze a save sets", () => {
  it("is named where it keeps more rows on screen than a laptop shows", async () => {
    const text = await frozenAt("A34");
    expect(text).toMatch(/^- Furrows frozen at A34 keeps rows 1 to 33 on screen, 495 pt: /mu);
    expect(text).toMatch(/ scarcely scroll into view; ` · frozen at A2` keeps header row 1 alone$/mu);
  });

  it("is not named where it keeps the header row", async () => {
    expect(await frozenAt("A2")).not.toContain("on screen");
  });
});
