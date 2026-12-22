// A ¶ typed on a line of a slide's words, as the folder parts the paragraphs of a table's cell: the words after it are
// the next paragraph, on a new slide and on one that stands. A slide that holds the sign itself, shown `\¶`, keeps it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function rows(...lines: readonly string[]): Promise<string> {
  const file = written("Rows.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${['# slide · layout "Title and Content"', "title: Leek rows", ...lines].join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

const paras = (file: string): string[] =>
  deckPart(file, "/ppt/slides/slide2.xml").split("<a:p>").slice(1).map((p) => [...p.matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").join("")).filter((p) => p !== "2");

async function put(file: string, from: string, to: string): Promise<{ readonly exit: number; readonly text: string }> {
  const text = readFileSync(slidePath(file, 2), "utf8");
  expect(text).toContain(from);
  writeFileSync(slidePath(file, 2), text.replace(from, to));
  return ao("save", file);
}

const BOX = "text box · x 7.00 y 5.00 w 5.00 h 1.40";

it("starts a new slide's next paragraph, in a content, a text box and the notes", async () => {
  const file = await rows("content:", "  • By the hedge ¶ Hoe in May", "  • Lift", `${BOX}: Six poles ¶ Two ties`, "notes: Say the leeks ¶ then the poles");
  expect(paras(file)).toEqual(["Leek rows", "By the hedge", "Hoe in May", "Lift", "Six poles", "Two ties"]);
  const shown = readFileSync(slidePath(file, 2), "utf8");
  expect(shown).toMatch(/^ {2}\{\w+\} • Hoe in May$/mu);
  expect(shown).toMatch(/^ {2}\{\w+\} Say the leeks\n {2}\{\w+\} then the poles$/mu);
  expect(shown).not.toContain("¶");
});

it("starts the next paragraph of a line and of a box that stand", async () => {
  const file = await rows("content:", "  • By the hedge", "  • Lift", `${BOX}: Six poles`, "notes: Say the leeks");
  expect((await put(file, "By the hedge", "By the hedge¶Hoe in May")).exit).toBe(0);
  const s = await put(file, "Six poles", "Six poles ¶ Two ties");
  expect(s.exit, s.text).toBe(0);
  expect(paras(file)).toEqual(["Leek rows", "By the hedge", "Hoe in May", "Lift", "Six poles", "Two ties"]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("keeps the sign where the slide's words hold it, and a cell's paragraphs", async () => {
  const file = await rows("content:", "  • The sign \\¶ ends a line", "table · x 7.00 y 5.00 w 5.00 h 1.00", "  | Bed | Job |", "  | Hedge ¶ Wall | Hoe |");
  const s = await put(file, "ends a line", "closes a line");
  expect(s.exit, s.text).toBe(0);
  const items = await rows("pieces · row", "  - heading: Sow ¶ Rake", "  - heading: Weed", "    text: Hoe");
  expect(paras(items).slice(1)).toEqual(["Sow ¶ Rake", "Weed", "Hoe"]);
  expect(paras(file)).toEqual(["Leek rows", "The sign ¶ closes a line", "Bed", "Job", "Hedge", "Wall", "Hoe"]);
});
