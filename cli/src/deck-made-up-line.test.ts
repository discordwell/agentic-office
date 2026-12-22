// A paragraph typed as the folder shows paragraphs, an anchor before its words, in a box or the notes of a slide that
// stands: an anchor the deck has nowhere is the agent's own, so the line is written as a new one and the receipt says how
// it was read. One a sign off that of a paragraph that is on no line now is that paragraph, mistyped.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const SLIDE = '# slide · layout "Title and Content"\ntitle: The oast house\ncontent:\n- Sacks go in dry\n- The doors stay open\nnotes: Ask who has the key.\n';

async function oast(): Promise<string> {
  const file = written("Oast house.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}
const slide = (file: string): string => readFileSync(slidePath(file, 2), "utf8");
const paragraphs = (file: string, part: string): string[] =>
  [...deckPart(file, part).matchAll(/<a:p>.*?<\/a:p>/gsu)]
    .map(([p]) => [...p.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(""))
    .filter((t) => t !== "" && !/^\d+$/u.test(t));

it("writes lines typed with made-up anchors as new ones, and says so", async () => {
  const file = await oast();
  writeFileSync(
    slidePath(file, 2),
    slide(file).replace(/^( *)(\{\w+\} • Sacks go in dry)$/mu, "$1$2\n$1{qq1rr2} • Wet sacks wait outside\n$1{ss3tt4} • No lamps inside"),
  );
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).toContain("{qq1rr2} and {ss3tt4} are no anchors of this deck and are left out: new lines get their own");
  expect(paragraphs(file, "/ppt/slides/slide2.xml")).toEqual([
    "The oast house",
    "Sacks go in dry",
    "Wet sacks wait outside",
    "No lamps inside",
    "The doors stay open",
  ]);
  expect(slide(file)).not.toContain("{qq1rr2}");
});

it("writes a line typed so under the notes", async () => {
  const file = await oast();
  writeFileSync(slidePath(file, 2), `${slide(file).trimEnd()}\n  {qq1rr2} Show the ladder last.\n`);
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(slide(file)).toMatch(/Ask who has the key\.\n {2}\{(?!qq1rr2)\w+\} Show the ladder last\./u);
});

it("reads a mistyped anchor of a line that is gone as that line's", async () => {
  const file = await oast();
  const [, a = ""] = /\{(\w+)\} • Sacks go in dry/u.exec(slide(file)) ?? [];
  const off = `${a.slice(0, 5)}${a.endsWith("q") ? "w" : "q"}`;
  writeFileSync(slidePath(file, 2), slide(file).replace(`{${a}} • Sacks go in dry`, `{${off}} • Sacks go in when dry`));
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).toContain(`{${off}} is no anchor of this deck: read as {${a}}, which is on no other line`);
  expect(slide(file)).toContain(`{${a}} • Sacks go in when dry`);
});
