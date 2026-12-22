// Slides typed one under another in one file of slides/, each under its own `# slide` line, are a slide each, in their
// order, where the last one's title and words took the others' place.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LEEKS = ['# slide · layout "Title and Content"', "title: Leeks", "content:", "- Sow in March", "- Hoe in May"];
const PEAS = ['# slide · layout "Title and Content"', "title: Peas", "content:", "- Stake them early", "notes: Bring twine."];
const KALE = ["# slide", "title: Kale", "content:", "- Net it"];

async function made(): Promise<string> {
  const file = written("Beds.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  return file;
}
const put = (file: string, name: string, lines: readonly string[]): void => writeFileSync(join(`${file}.ao`, "slides", name), `${lines.join("\n")}\n`);
/** Each slide of the folder by its title and the words of its list and notes, in order. */
const slides = (file: string): string[] =>
  readdirSync(join(`${file}.ao`, "slides")).sort().slice(1).map((f) => {
    const text = readFileSync(join(`${file}.ao`, "slides", f), "utf8");
    return ["Leeks", "Peas", "Kale", "Sow in March", "Hoe in May", "Stake them early", "Bring twine.", "Net it", "Beans"].filter((w) => text.includes(w)).join(" / ");
  });

it.each([
  ["with dashes between them", ["", "---", ""]],
  ["one right under another", []],
])("three slides in a new file, %s", async (_, between) => {
  const file = await made();
  put(file, "01a.md", [...LEEKS, ...between, ...PEAS, ...between, ...KALE]);
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).toMatch(/slides\/01a\.md line 1: the 3 slides typed in this file are read as a file each/u);
  expect(slides(file)).toEqual(["Leeks / Sow in March / Hoe in May", "Peas / Stake them early / Bring twine.", "Kale / Net it"]);
});

it("a slide typed under a slide that stands goes right after it, and one that is refused stays to be mended", async () => {
  const file = await made();
  put(file, "01a.md", LEEKS);
  put(file, "01b.md", ['# slide · layout "Title Only"', "title: Beans"]);
  expect((await ao("save", file)).exit).toBe(0);
  const at = slidePath(file, 2);
  writeFileSync(at, `${readFileSync(at, "utf8").replace("Hoe in May", "Hoe in June")}\n${PEAS.join("\n").replace("Title and Content", "Beds")}\n`);
  const first = await ao("save", file);
  expect(first.exit).toBe(1);
  expect(slides(file).map((s) => s.split(" / ")[0])).toEqual(["Leeks", "Peas", "Beans"]);
  const peas = join(`${file}.ao`, "slides", readdirSync(join(`${file}.ao`, "slides")).sort()[2] ?? "");
  writeFileSync(peas, readFileSync(peas, "utf8").replace('"Beds"', '"Title and Content"'));
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(slides(file)).toEqual(["Leeks / Sow in March", "Peas / Stake them early / Bring twine.", "Beans"]);
});
