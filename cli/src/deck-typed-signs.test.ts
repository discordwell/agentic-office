// What a text editor or a script leaves in a slide's file beside its words: a byte order mark, other line ends, spaces
// at each line's end, a dash for a bullet, a vertical tab for a line break, a control character. None of them is a word
// of the slide, none stops the save, and a line whose own words end in a space keeps it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { partsRewritten } from "./testing/decks.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function rows(): Promise<string> {
  const file = written("Rows.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = [
    '# slide · layout "Title Only"',
    "title: Leek rows",
    "table · x 0.60 y 1.85 w 6.00 h 1.20",
    "  | Bed | Leeks |",
    "  | Hedge | 41 |",
    "text box · x 7.00 y 1.85 w 5.00 h 2.00:",
    "  • By the hedge",
    "    • Twice",
    "  • Hoe in May",
    "notes:",
    "  Say the leeks first.",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${slide.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

const xml = (file: string): string => deckPart(file, "/ppt/slides/slide2.xml");
/** Slide 2's paragraphs, a line break as "/". */
const paras = (file: string): string[] =>
  xml(file).split("<a:p>").slice(1).map((p) => [...p.matchAll(/<a:br(?:\/>|>)|<a:t>([^<]*)/gu)].map((m) => m[1] ?? "/").join(""));

async function put(file: string, to: (text: string) => string): Promise<{ readonly exit: number; readonly text: string }> {
  writeFileSync(slidePath(file, 2), to(readFileSync(slidePath(file, 2), "utf8")));
  return ao("save", file);
}

const JUNE = ["Leek rows", "Bed", "Leeks", "Hedge", "41", "By the hedge", "Twice", "Hoe in June"];
const june = (t: string): string => t.replace("Hoe in May", "Hoe in June");

describe("a slide's file saved by an editor of its own ways", () => {
  it.each([
    ["a byte order mark", (t: string) => `\uFEFF${june(t)}`],
    ["the line ends of Windows", (t: string) => june(t).replaceAll("\n", "\r\n")],
    ["two spaces at each line's end", (t: string) => june(t).replaceAll("\n", "  \n")],
    ["a tab at each line's end", (t: string) => june(t).replaceAll("\n", "\t\n")],
  ])("changes the one line that changed, with %s", async (_, to) => {
    const file = await rows();
    const s = await put(file, to);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain("1 change written");
    expect(paras(file).filter((p) => p !== "2")).toEqual(JUNE);
    expect(xml(file)).not.toMatch(/[ \t]<\/a:t>/u);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("reads a dash after a line's anchor as the bullet that stood there", async () => {
    const file = await rows();
    const s = await put(file, (t) => june(t).replace(/(\} )[•–] /gu, "$1- "));
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain("1 change written");
    expect(paras(file).filter((p) => p !== "2")).toEqual(JUNE);
    expect(xml(file)).not.toContain("<a:buNone");
  });

  it("writes a vertical tab as a line break, and leaves out a character no slide can hold", async () => {
    const file = await rows();
    const s = await put(file, (t) => t.replace("Hoe in May", "Hoe\u000bin \u0007June").replace("Leek rows", "Kale rows"));
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/line \d+: U\+0007, which no slide can hold, left out of its words/u);
    expect(paras(file)).toEqual(expect.arrayContaining(["Kale rows", "Hoe/in June"]));
  });
});

it("keeps the space at the end of a line's own words where another word of it changes", async () => {
  const file = await rows();
  const bytes = partsRewritten(new Uint8Array(readFileSync(file)), (d) => d.slides.slice(1, 2).map((x) => x.part), (x) => x.replace("By the hedge<", "By the hedge <"));
  writeFileSync(file, bytes);
  await ao("open", file, "--fresh");
  const s = await put(file, (t) => t.replace("By the hedge", "By the wall"));
  expect(s.exit, s.text).toBe(0);
  expect(paras(file)).toContain("By the wall ");
});
