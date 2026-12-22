// A line added one level down, where no line of its level shows a size, is no larger than the line it is under: in a
// body whose lines were set smaller than the level's own size it takes theirs, also under a line added with it, and in
// one at the layout's sizes it keeps its level's own.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";

afterEach(removeCopies);

/** A new deck whose slide 2 holds three lines in its content, at `size` points where given, saved. */
async function deck(size: number | null): Promise<string> {
  const file = written("Kite day.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const content = `content${size === null ? "" : ` · text ${size} pt`}:`;
  const lines = ["  • Bring a long tail", "  • Tie the bridle", "  • Wind the reel"];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${layout}"`, "title: Kite day", content, ...lines, ""].join("\n"));
  await ao("save", file);
  return file;
}

/** Lines written under the line of slide 2 that holds these words, or the lines under its flag, and the save's exit. */
async function under(file: string, words: string, ...lines: string[]): Promise<number> {
  const path = slidePath(file, 2);
  const all = readFileSync(path, "utf8").split("\n");
  const at = all.findIndex((l) => l.endsWith(words)) + 1;
  all.splice(all[at]?.trim().startsWith("⚑") === true ? at + 1 : at, 0, ...lines);
  writeFileSync(path, all.join("\n"));
  return (await ao("save", file)).exit;
}

/** Each paragraph of slide 2's content in the saved file: its level, the size its words state, and its words. */
function paragraphs(file: string): string[] {
  const { deck: d, xml } = savedDeck(file);
  const s = d.slides[1];
  return [...(s === undefined ? "" : xml(s.part)).matchAll(/<a:p>.*?<\/a:p>/gsu)].flatMap(([p]) => {
    const words = /<a:t>([^<]*)/u.exec(p)?.[1] ?? "";
    if (words === "" || words === "Kite day" || /^\d+$/u.test(words)) return [];
    const [level, size] = [/ lvl="(\d)"/u.exec(p)?.[1] ?? "0", /<a:rPr[^>]* sz="(\d+)"/u.exec(p)?.[1]];
    return [`${Number(level) + 1} ${size === undefined ? "its level's" : Number(size) / 100}: ${words}`];
  });
}

it("gives a line added one level down the size of the line it is under where that is the smaller", async () => {
  const file = await deck(16);
  expect(await under(file, "Tie the bridle", "    • With a bowline")).toBe(0);
  expect(await under(file, "Wind the reel", "  • Walk upwind", "    • Past the hedge", "      • Not over the road")).toBe(0);
  expect(paragraphs(file)).toEqual([
    "1 16: Bring a long tail",
    "1 16: Tie the bridle",
    "2 16: With a bowline",
    "1 16: Wind the reel",
    "1 16: Walk upwind",
    "2 16: Past the hedge",
    "3 16: Not over the road",
  ]);
});

it("leaves a line added one level down its level's own size under a line at the layout's size", async () => {
  const file = await deck(null);
  expect(await under(file, "Tie the bridle", "    • With a bowline")).toBe(0);
  expect(paragraphs(file)).toEqual([
    "1 its level's: Bring a long tail",
    "1 its level's: Tie the bridle",
    "2 its level's: With a bowline",
    "1 its level's: Wind the reel",
  ]);
});
