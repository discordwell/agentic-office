// A bullet or a line of words typed at the left edge under the text of a box or placeholder of a slide that stands is a
// line of that text, as on a new slide, where the save refused it as an item of a pieces block or as a form of its own.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function beans(): Promise<string> {
  const file = written("Trellis plan.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), '# slide · layout "Title and Content"\ntitle: The beans\ncontent:\n- Sow them in May\n- Water them daily\nnotes: Bring the canes.\n');
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}
/** What a save makes of slide 2 with `lines` typed after the line that ends so. */
async function after(ends: string, ...lines: readonly string[]) {
  const file = await beans();
  const at = slidePath(file, 2);
  const text = readFileSync(at, "utf8");
  const next = text.split("\n").flatMap((l) => (l.endsWith(ends) ? [l, ...lines] : [l]));
  expect(next.length).toBe(text.split("\n").length + lines.length);
  writeFileSync(at, next.join("\n"));
  const out = await ao("save", file);
  const slide = await reread(file, 2);
  return { ...out, slide, words: [...slide.matchAll(/^ {2}\{\w+\} (.*)$/gmu)].map((m) => m[1]) };
}
const REST = ["The beans", "• Sow them in May", "• Water them daily"] as const;

it.each([
  ["- ", ["- Tie them to the canes", "- Pick them in July"]],
  ["• ", ["• Tie them to the canes", "• Pick them in July"]],
])("%s under a placeholder's bullets is a bullet of it", async (_, lines) => {
  const { exit, text, words } = await after("Water them daily", ...lines);
  expect(exit, text).toBe(0);
  expect(words.slice(0, 5)).toEqual([...REST, "• Tie them to the canes", "• Pick them in July"]);
  expect(text).toContain("the bullets typed at the left edge under this line are read as its lines");
});

it("bullets and words under a new box's line are the box's", async () => {
  const { exit, text, slide } = await after("Water them daily", "text box · x 1.00 y 5.00 w 6.00 h 1.20", "Ask at the shed", "- for canes", "- for string");
  expect(exit, text).toBe(0);
  expect(text).toContain("the lines typed at the left edge under this line are read as its words");
  expect(slide).toMatch(/^\{\w+\} text box · x 1\.00 y 5\.00 [^\n]*\n {2}\{\w+\} Ask at the shed\n {2}\{\w+\} • for canes\n {2}\{\w+\} • for string$/mu);
});

it("a bullet under the title is no line of it, and a line that names a piece no layout has stays refused", async () => {
  const title = await after("The beans", "- A row a week");
  expect(title.exit).toBe(1);
  expect(title.words.slice(0, 3)).toEqual([...REST]);
  const named = await after("Water them daily", "sidebar: Buy string");
  expect(named.exit).toBe(1);
  expect(named.words.slice(0, 3)).toEqual([...REST]);
});
