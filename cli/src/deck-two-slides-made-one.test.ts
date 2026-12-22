// Two slides made one: the lines of a slide put on the file of the slide before it, whose own file is deleted. One save
// copies its pieces, adds its notes and deletes it; its slide number's line, which stands among them, stays no line of
// a second number and keeps no slide from going. A footer or a date of other words is still named with what to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const LEEKS = ["title: Leek rows", "text box · x 0.60 y 1.85 w 5.00 h 0.50: By the hedge"];
const BEANS = [
  "title: Bean poles",
  "text box · x 7.00 y 1.85 w 5.00 h 0.50: Six poles by the wall",
  "table · x 7.00 y 3.00 w 5.00 h 1.20",
  "  | Pole | Beans |",
  "  | One | 12 |",
  "notes:",
  "  Then the beans.",
];

/** A deck of an empty first slide, one of the leeks and one of the beans, each with its number; `deck`: lines of deck.md. */
async function plots(deck: (md: string) => string = (md) => md): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const folder = `${file}.ao`;
  const put = (name: string, lines: readonly string[]): void =>
    writeFileSync(join(folder, "slides", name), `${['# slide · layout "Title Only"', ...lines].join("\n")}\n`);
  put("01a.md", LEEKS);
  put("01b.md", BEANS);
  writeFileSync(join(folder, "deck.md"), deck(readFileSync(join(folder, "deck.md"), "utf8")));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

const linesOf = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8").trimEnd().split("\n").filter((l) => !/^\s*⚑/u.test(l));
const bare = (l: string): string => l.replace(/\{\w+\} ?/gu, "");

/** Slide 3's lines but its head and title, `as` they are to read, after slide 2's own; slide 3's file deleted. */
function merged(file: string, as: (l: string) => string = (l) => l): void {
  const [mine, others] = [linesOf(file, 2), linesOf(file, 3).slice(3)];
  writeFileSync(slidePath(file, 2), `${[...mine, ...others.map(as)].join("\n")}\n`);
  rmSync(slidePath(file, 3));
}

const words = (file: string, n: number): string[] =>
  [...deckPart(file, `/ppt/slides/slide${n}.xml`).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "");
const numbers = (file: string, n: number): number =>
  [...deckPart(file, `/ppt/slides/slide${n}.xml`).matchAll(/type="slidenum"/gu)].length;

describe("two slides made one", () => {
  for (const [how, as] of [["with their anchors", (l: string) => l], ["without their anchors", bare]] as const)
    it(`takes the second one's lines ${how} in one save`, async () => {
      const file = await plots();
      merged(file, as);
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toMatch(/^- slides\/\S+: slide \{\w+\} deleted: Bean poles$/mu);
      expect(s.text).toMatch(/^- slides\/\S+ line \d+: the slide shows its own slide number, \{\w+\}: this line adds no second one$/mu);
      expect(words(file, 2)).toEqual(expect.arrayContaining(["Leek rows", "By the hedge", "Six poles by the wall", "Pole", "12"]));
      expect(numbers(file, 2)).toBe(1);
      expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^notes \{\w+\}:\n  \{\w+\} Then the beans\.$/mu);
      expect(linesOf(file, 2).filter((l) => l.includes(" slide number "))).toHaveLength(1);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

  it("takes the second one's lines on a copy of the first", async () => {
    const file = await plots();
    const [mine, others] = [linesOf(file, 2), linesOf(file, 3).slice(3)];
    writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `${[...mine, ...others].join("\n")}\n`);
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/^- slides\/\S+: slide \{\w+\} deleted: Bean poles$/mu);
    expect(linesOf(file, 2).join("\n")).not.toContain("Six poles");
    expect(readFileSync(slidePath(file, 3), "utf8")).toMatch(/title [^]*Leek rows[^]*Six poles by the wall[^]*Then the beans/u);
    expect(linesOf(file, 3).filter((l) => l.includes(" slide number "))).toHaveLength(1);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it.each([
    ["at the file's end", 2, (lines: readonly string[]) => lines.length],
    ["above the rows of a table, which stay the table's", 2, (lines: readonly string[]) => lines.findIndex((l) => l.startsWith("  | "))],
    ["above the rows of a table, the slide's own line again", 3, (lines: readonly string[]) => lines.findIndex((l) => l.startsWith("  | "))],
  ])("asks nothing where the second number is all that was put there, %s", async (_, of, at) => {
    const file = await plots();
    const number = linesOf(file, of).find((l) => l.includes(" slide number ")) ?? "";
    const [lines, held] = [linesOf(file, 3), words(file, 3)];
    writeFileSync(slidePath(file, 3), `${lines.toSpliced(at(lines), 0, number).join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(numbers(file, 3)).toBe(1);
    expect(words(file, 3)).toEqual(held);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("keeps the slide's number where the other slide's stands in its place", async () => {
    const file = await plots();
    const [own, other] = [2, 3].map((n) => linesOf(file, n).find((l) => l.includes(" slide number ")) ?? "");
    const text = readFileSync(slidePath(file, 2), "utf8");
    writeFileSync(slidePath(file, 2), text.replace(own ?? "", other ?? ""));
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(numbers(file, 2)).toBe(1);
  });

  it("names a footer of other words with where they go, and deletes the slide", async () => {
    const file = await plots((md) => md.replace(/^footer:.*$/mu, "footer: Allotment notes"));
    expect(linesOf(file, 3).join("\n")).toContain("footer");
    merged(file, (l) => (l.includes(" footer ") ? l.replace("Allotment notes", "Bean notes") : l));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(1);
    expect(s.text).toMatch(/not written: .*deck\.md's `footer:` line/u);
    expect(s.text).toMatch(/slide \{\w+\} deleted: Bean poles$/mu);
  });
});
