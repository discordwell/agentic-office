// The marks of a new card's lines are bold, italic and underlined on the slide as on any other line, over the look the
// card gives the words, in its label, heading, figure, text, chip, badge, bars and the title over a row and in a
// timeline's steps, on a new slide and on one that stands. A \* is an asterisk, and a mark never closed is the
// characters typed, no backslash with them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function opened(name: string): Promise<string> {
  const file = written(name, smallDeck("Hop yard", [{ layout: "Title Only", pieces: [titleOf("Hop yard")] }]));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** Each run of the slide's words with b, i and u for its bold, italic and underline, a paragraph a line. */
const runs = (file: string, n: number): string[] =>
  [...deckPart(file, `/ppt/slides/slide${n}.xml`).matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) =>
    [...p[0].matchAll(/<a:r>(.*?)<a:t>(.*?)<\/a:t><\/a:r>/gsu)]
      .map(([, look = "", words = ""]) => {
        const on = [/ b="1"/u.test(look) ? "b" : "", / i="1"/u.test(look) ? "i" : "", / u="sng"/u.test(look) ? "u" : ""];
        return `${on.join("")}(${words})`;
      })
      .join(""),
  );

async function saved(file: string, lines: readonly string[]): Promise<void> {
  writeFileSync(
    join(`${file}.ao`, "slides", "01a.md"),
    ['# slide · layout "Title Only"', "title: Bines", ...lines, ""].join("\n"),
  );
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/not written/iu);
  expect(s.exit).toBe(0);
}

it("writes the marks of a card's label, heading and text as its words' look", async () => {
  const file = await opened("Hop cards.pptx");
  await saved(file, [
    "pieces · row",
    "  - label: The *first* week",
    "    heading: String **and** *train*",
    "    text: Walk **the** rows, 3 * 4",
    "  - heading: Pick",
    "    text: ***Both*** <u>yards</u> with \\*stars\\*",
  ]);
  const said = runs(file, 2);
  expect(said).toContain("b(The )bi(first)b( week)");
  expect(said).toContain("b(String )b(and)b( )bi(train)");
  expect(said).toContain("(Walk )b(the)( rows, 3 * 4)");
  expect(said).toContain("bi(Both)( )u(yards)( with *stars*)");
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} Walk \*\*the\*\* rows, 3 \* 4$/mu);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("writes them in a figure, chip, badge, bar and the title over the row", async () => {
  const file = await opened("Hop parts.pptx");
  await saved(file, [
    "pieces · row · title The *late* bines",
    "  - stat: **41**",
    "    text: Poles *in* leaf",
    "  - chip: A *dry* week",
    "    badge: **new**",
    "    text: Kiln",
    "    bar: 3 *Now* · 5 Then",
  ]);
  const said = runs(file, 2);
  for (const words of ["b(41)", "(Poles )i(in)( leaf)", "b(A )bi(dry)b( week)", "b(new)", "i(Now)", "(Then)"])
    expect(said).toContain(words);
  expect(said).toContain("b(The )bi(late)b( bines)");
});

it("writes them in a timeline's steps, on a slide that stands", async () => {
  const file = await opened("Hop steps.pptx");
  const path = slidePath(file, 1);
  const steps = ["pieces · timeline", "  - heading: Week *one*", "    text: Hang **the** strings", "  - heading: Week two", "    text: **Pick** them"];
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${steps.join("\n")}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  const said = runs(file, 1);
  for (const words of ["b(Week )bi(one)", "(Hang )b(the)( strings)", "b(Pick)( them)"]) expect(said).toContain(words);
});

it("writes a mark never closed as typed, with no backslash", async () => {
  const file = await opened("Hop open.pptx");
  await saved(file, ["pieces · row", "  - heading: Pick", "    text: Walk **the rows", "  - heading: Dry", "    text: Two days"]);
  expect(runs(file, 2)).toContain("(Walk **the rows)");
});

it("writes a ↵ in a card's words as a line break", async () => {
  const file = await opened("Hop lines.pptx");
  await saved(file, ["pieces · row", "  - heading: Pick↵and dry", "    text: Walk **the↵rows** twice", "  - heading: Store", "    text: Two days"]);
  const xml = deckPart(file, "/ppt/slides/slide2.xml");
  expect(xml.match(/<a:br>/gu)).toHaveLength(2);
  expect(runs(file, 2)).toContain("b(Pick)b(and dry)");
  const lines = readFileSync(slidePath(file, 2), "utf8");
  expect(lines).toContain("} **Pick↵and dry**\n");
  expect(lines).toMatch(/Walk \*\*the↵rows\*\* twice$/mu);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
