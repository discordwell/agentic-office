// A new slide whose file holds a boxed chart or picture and a new text box, with no words in its content placeholder,
// is written whole in one save, in either line order: the chart or picture takes the empty placeholder's place, so the
// text box is no longer refused for it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const CHART = [
  "chart column · x 6.90 y 2.00 w 5.80 h 4.00",
  "  title: Bushels",
  "  categories: Orchard · Paddock",
  '  series "Bushels": 14 · 8',
];
const PICTURE = ["picture · x 6.90 y 2.00 w 4.00 h 4.00: crate.png", "  alt: A crate of apples"];
const BOX = "text box · x 0.60 y 2.00 w 5.80 h 1.00: The orchard gave 14 bushels.";

/** A new deck given a slide of `lines` under its head and title, saved once; the deck's path and the save's text. */
async function saved(name: string, lines: readonly string[]): Promise<{ file: string; text: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(dirname(file), "crate.png"), framedSquarePng(40, 10, 29));
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Apples by field", ...lines, ""].join("\n"),
  );
  const s = await ao("save", file);
  return { file, text: s.text };
}

/** The new slide's piece lines, each without its anchor and facts: what kind of piece it is and its words. */
const piecesOf = (file: string): string[] =>
  readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .filter((l) => /^\{[a-z0-9]+\} /u.test(l))
    .map((l) => l.replace(/^\{[a-z0-9]+\} /u, "").replace(/ · x [\d.]+ y .*?(: |$)/u, "$1"));

it.each([
  ["a chart, then a text box", [...CHART, BOX]],
  ["a text box, then a chart", [BOX, ...CHART]],
])("writes %s on a new slide in one save", async (_, lines) => {
  const { file, text } = await saved("Apples.pptx", lines);
  expect(text).not.toMatch(/Not written/u);
  const pieces = piecesOf(file);
  expect(pieces.filter((p) => p.startsWith("chart, clustered column, \"Bushels\""))).toHaveLength(1);
  expect(pieces.filter((p) => p.endsWith("The orchard gave 14 bushels."))).toHaveLength(1);
  expect(pieces.filter((p) => p.startsWith("content"))).toEqual([]);
});

it("writes a picture and a text box on a new slide in one save", async () => {
  const { file, text } = await saved("Crates.pptx", [BOX, ...PICTURE]);
  expect(text).not.toMatch(/Not written/u);
  const pieces = piecesOf(file);
  expect(pieces.filter((p) => p.startsWith("picture"))).toHaveLength(1);
  expect(pieces.filter((p) => p.endsWith("The orchard gave 14 bushels."))).toHaveLength(1);
});
