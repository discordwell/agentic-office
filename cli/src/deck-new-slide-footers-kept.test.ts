// A new slide's lines of its date and footer. Where the slide's layout places them, one save writes both. Where it
// places neither, each is refused and comes back in the folder as written, at the left edge, not laid under the line
// above it as its words. The next save, the slide standing by then, names the date again and gives the slide the footer
// its line asks for.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const KEPT = [
  "date · x 0.92 y 6.95 w 3.00 h 0.40: 2032-04-09",
  "footer · x 4.42 y 6.95 w 4.50 h 0.40: Saltmoor office",
];
const NUMBER = "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧";

const lineOf = (words: string): string => words.replace(/^(\w+) .*: /u, "$1: ");

/** A new deck, and the layout theme.md lists with the placeholders `holds` starts. */
async function deck(holds: string): Promise<{ readonly file: string; readonly layout: string }> {
  const file = written("Saltmoor.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  return { file, layout: new RegExp(`^- "([^"]+)": ${holds}`, "mu").exec(theme)?.[1] ?? "" };
}

const slide = (file: string, lines: readonly string[]): void =>
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
const refused = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

it("writes a new slide's date and footer lines in the save that adds it, and lets its number come", async () => {
  const { file, layout } = await deck("title, content · ");
  slide(file, [`# slide · layout "${layout}"`, "title: Oarlocks counted", "content:", "  Nine in the shed", ...KEPT, NUMBER]);
  expect(refused((await ao("save", file)).text)).toEqual([]);
  const now = readFileSync(slidePath(file, 2), "utf8");
  for (const l of KEPT) expect(now).toMatch(new RegExp(`^\\{\\w+\\} ${lineOf(l).replace(": ", " · .*: ")}$`, "mu"));
  expect(now.match(/^\{\w+\} slide number · .*⟦slide number⟧$/gmu)).toHaveLength(1);
});

it("keeps each refused line of a new slide as written, and the next save names the date and adds the footer", async () => {
  const { file, layout } = await deck("kicker, title, subtitle");
  slide(file, [`# slide · layout "${layout}"`, "title: Oarlocks counted", "subtitle: Nine in the shed", ...KEPT]);
  expect(refused((await ao("save", file)).text)).toHaveLength(2);
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  expect(KEPT.map((l) => lines.includes(l))).toEqual([true, true]);
  const named = refused((await ao("save", file)).text);
  expect(named.map((l) => /line (\d+):/u.exec(l)?.[1])).toEqual([String(lines.indexOf(KEPT[0] ?? "") + 1)]);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{\w+\} footer · .*: Saltmoor office$/mu);
});
