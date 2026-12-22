// A slide's file typed anew under another layout, with its head line's anchor and no other: one save gives the slide
// the layout, changes the words of the places both layouts have, writes the new layout's others and takes what the
// file no longer holds off the slide, where it was refused at every save for its title.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const FROM = {
  "Title Only": ["title: Leek rows", "text box · x 0.60 y 1.85 w 5.00 h 0.50: By the hedge"],
  "Title and Content": ["title: Leek rows", "content:", "  • By the hedge", "  • Hoe in May"],
};
const TO = {
  "Title Only": ["title: Bean poles", "text box · x 7.00 y 1.85 w 5.00 h 0.50: Six poles", "text box · x 7.00 y 3.85 w 5.00 h 0.50: Tie them twice"],
  "Title and Content": ["title: Bean poles", "content:", "  • Six poles", "  • Tie them twice"],
  Agenda: ["title: Bean poles", "content:", "  • Six poles", "  • Tie them twice"],
  "Two Content": ["title: Bean poles", "left:", "  • Six poles", "right:", "  • Tie them twice"],
  "Title Slide": ["title: Bean poles", "kicker: Six poles", "subtitle: Tie them twice"],
};
type From = keyof typeof FROM;

/** A deck whose slide 2 has the layout and holds its lines. */
async function plots(layout: From): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${[`# slide · layout "${layout}"`, ...FROM[layout]].join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

const read = (file: string): string => readFileSync(slidePath(file, 2), "utf8");

/** Slide 2's file with these lines alone under its head line, which names `layout`; then a save. */
async function anew(file: string, layout: string, lines: readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
  const head = (read(file).split("\n")[0] ?? "").replace(/layout "[^"]*"/u, `layout "${layout}"`);
  writeFileSync(slidePath(file, 2), `${[head, ...lines].join("\n")}\n`);
  return ao("save", file);
}

const words = (file: string): string[] =>
  [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").filter((t) => /[a-z]/u.test(t));

const cases = (Object.keys(FROM) as From[]).flatMap((from) =>
  Object.entries(TO).flatMap(([to, lines]) => (from === to ? [] : [[from, to, lines] as const])),
);

describe("a slide typed anew under another layout", () => {
  it.each(cases)("goes from %s to %s in one save", async (from, to, lines) => {
    const file = await plots(from);
    const s = await anew(file, to, lines);
    expect(s.exit, s.text).toBe(0);
    expect(read(file).split("\n")[0]).toContain(`layout "${to}"`);
    expect(words(file).sort()).toEqual(["Bean poles", "Six poles", "Tie them twice"]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("keeps a line of its content that is typed as it was", async () => {
    const file = await plots("Title and Content");
    const was = /\{(\w+)\} (?:• )?Hoe in May/u.exec(read(file))?.[1] ?? "none";
    const s = await anew(file, "Agenda", ["title: Leek rows", "content:", "  • Six poles", "  • Hoe in May"]);
    expect(s.exit, s.text).toBe(0);
    expect(read(file)).toMatch(new RegExp(`\\{${was}\\} (?:• )?Hoe in May`, "u"));
    expect(words(file).sort()).toEqual(["Hoe in May", "Leek rows", "Six poles"]);
  });

  it("keeps the slide's number, which no line of a new slide shows, and says so", async () => {
    const file = await plots("Title Only");
    const s = await anew(file, "Title Only", TO["Title Only"]);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/^- slides\/\S+: typed anew with no line of its slide number, which the slide keeps/mu);
    expect(deckPart(file, "/ppt/slides/slide2.xml")).toContain('type="sldNum"');
    writeFileSync(slidePath(file, 2), read(file).replace(/^\{\w+\} slide number .*\n/mu, ""));
    expect((await ao("save", file)).exit).toBe(0);
    expect(deckPart(file, "/ppt/slides/slide2.xml")).not.toContain('type="sldNum"');
  });

  it("asks nothing with the line of a place it leaves empty", async () => {
    const file = await plots("Title Only");
    const s = await anew(file, "Two Content", ["title: Bean poles", "left:", "  • Six poles", "right:"]);
    expect(s.exit, s.text).toBe(0);
    expect(words(file).sort()).toEqual(["Bean poles", "Six poles"]);
    expect(read(file)).toMatch(/^\{\w+\} right · /mu);
  });

  it("writes none of it where the layout is none of the deck's, and says so once", async () => {
    const file = await plots("Title Only");
    const s = await anew(file, "Garden Plan", ["title: Bean poles", "left: Six poles"]);
    expect(s.exit, s.text).toBe(1);
    expect(s.text).toMatch(/^- slides\/\S+: not written: no layout is named "Garden Plan": .*"Two Content".* Nothing of this file is written until its first line names one of them/mu);
    expect(s.text.match(/not written:/gu)).toHaveLength(1);
    expect(words(file).sort()).toEqual(["By the hedge", "Leek rows"]);
  });
});
