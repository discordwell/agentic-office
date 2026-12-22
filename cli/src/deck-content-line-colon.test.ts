// A standing piece's words typed anew under its own line, which ends in a colon as a new piece's does, or starts them
// after it: the new lines take the old ones' place, all of them, in one save, and no line is refused.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a title, a content of three lines and a text box with its words on its line. */
async function plots(): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = [
    '# slide · layout "Two Content"',
    "title: Leek rows",
    "left:",
    "  • By the hedge",
    "  • Hoe in May",
    "  • Lift in October",
    "right: Twelve poles",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${slide.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

/** The block of the line that `find` names, replaced by its anchor and `head` with `under` below it; then a save. */
async function over(file: string, find: string, head: string, under: (own: readonly string[]) => readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const at = lines.findIndex((l) => l.slice(9).startsWith(find));
  const end = lines.findIndex((l, i) => i > at && !/^\s+\S/u.test(l));
  writeFileSync(
    slidePath(file, 2),
    [...lines.slice(0, at), `${(lines[at] ?? "").slice(0, 8)} ${head}`, ...under(lines.slice(at + 1, end)), ...lines.slice(end)].join("\n"),
  );
  return ao("save", file);
}

/** The words of slide 2's paragraphs. */
const paras = (file: string): string[] =>
  deckPart(file, "/ppt/slides/slide2.xml")
    .split("<a:p>")
    .slice(1)
    .map((p) => [...p.matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").join(""));

describe("a content's words typed anew under its own line", () => {
  it.each([
    ["a colon and nothing after it", "left:"],
    ["its box and a colon", "left · x 0.60 y 1.65 w 5.87 h 4.90:"],
    ["no colon", "left"],
  ])("take the place of all the old ones, with %s", async (_, head) => {
    const file = await plots();
    const s = await over(file, "left", head, () => ["  • Sow in rows", "  • Water twice"]);
    expect(s.exit, s.text).toBe(0);
    expect(paras(file)).toEqual(["Leek rows", "Sow in rows", "Water twice", "Twelve poles", expect.any(String)]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("starts them after the colon, and the lines under it follow", async () => {
    const file = await plots();
    const s = await over(file, "left", "left: Sow in rows", () => ["  • Water twice", "  • Tie the tops", "  • Lift", "  • Store"]);
    expect(s.exit, s.text).toBe(0);
    expect(paras(file)).toEqual(["Leek rows", "Sow in rows", "Water twice", "Tie the tops", "Lift", "Store", "Twelve poles", expect.any(String)]);
  });

  it("keeps the lines that stand under a line given a colon, with one of them changed and one taken out", async () => {
    const file = await plots();
    const s = await over(file, "left", "left:", (own) => own.filter((l) => !l.includes("Hoe")).map((l) => l.replace("hedge", "wall")));
    expect(s.exit, s.text).toBe(0);
    expect(paras(file)).toEqual(["Leek rows", "By the wall", "Lift in October", "Twelve poles", expect.any(String)]);
  });
});

it("puts a place's words on the lines under it in place of those on its line, which ends in a colon", async () => {
  const file = await plots();
  const s = await over(file, "right", "right:", () => ["  • Twenty poles", "  • Six ties"]);
  expect(s.exit, s.text).toBe(0);
  expect(paras(file).slice(4, 6)).toEqual(["Twenty poles", "Six ties"]);
});
