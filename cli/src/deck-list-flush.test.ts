// Bullets typed at the left edge under a content's or a text box's lines on a slide that stands are its next lines, as
// they are on a new slide; under a title they are no words of it, and the save says so.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function rows(layout: string, ...lines: readonly string[]): Promise<string> {
  const file = written("Rows.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${[`# slide · layout "${layout}"`, "title: Leek rows", ...lines].join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

const paras = (file: string): string[] =>
  deckPart(file, "/ppt/slides/slide2.xml").split("<a:p>").slice(1).map((p) => [...p.matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").join("")).filter((p) => p !== "2");

/** `lines` put after the line of slide 2 that holds `words`, and a save. */
async function after(file: string, words: string, ...lines: readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
  const text = readFileSync(slidePath(file, 2), "utf8").split("\n");
  writeFileSync(slidePath(file, 2), text.flatMap((l) => (l.includes(words) ? [l, ...lines] : [l])).join("\n"));
  return ao("save", file);
}

it("adds them to a content's list and to a text box's, and says how it read them", async () => {
  const file = await rows("Title and Content", "content:", "  • By the hedge", "  • Lift", "text box · x 7.00 y 5.00 w 5.00 h 1.80:", "  • Six poles");
  const s = await after(file, "Lift", "• Store in sand", "- Eat by March");
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toContain("the bullets typed at the left edge under this line are read as its lines");
  const box = await after(file, "Six poles", "* Two ties");
  expect(box.exit, box.text).toBe(0);
  expect(paras(file)).toEqual(["Leek rows", "By the hedge", "Lift", "Store in sand", "Eat by March", "Six poles", "Two ties"]);
});

it("takes none for words of a title", async () => {
  const file = await rows("Title Only");
  const s = await after(file, "Leek rows", "• By the hedge");
  expect(s.exit).toBe(1);
  expect(s.text).toContain("• By the hedge");
  expect(paras(file)).toEqual(["Leek rows"]);
});
