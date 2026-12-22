// A row typed as the folder shows rows, an anchor before each cell, in a table that stands: anchors the deck has nowhere
// are the agent's own, so the row is written as a new one and the receipt says how it was read. A row whose anchors are
// a sign off those of a row that is on no line now is that row, mistyped, and stays.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Bales by month",
  "content:",
  "  | Month | Bales |",
  "  | May | 14 |",
  "  | June | 19 |",
  "",
].join("\n");

async function bales(): Promise<string> {
  const file = written("Bales.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

const slide = (file: string): string => readFileSync(slidePath(file, 2), "utf8");
const rowsOf = (file: string): string[] =>
  [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].map(([tr]) =>
    [...tr.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(" | "),
  );

it("writes a row typed with made-up anchors as a new row, and says so", async () => {
  const file = await bales();
  writeFileSync(slidePath(file, 2), slide(file).replace(/^( *\|.* June \|.*)$/mu, "$1\n  | {qq1rr2} July | {ss3tt4} 23 |\n  | {uu5vv6} August | 31 |"));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text).not.toContain("Not written");
  expect(text).toContain("{qq1rr2} and {ss3tt4} are no anchors of this deck: read as a new row, whose cells get anchors of their own");
  expect(rowsOf(file)).toEqual(["Month | Bales", "May | 14", "June | 19", "July | 23", "August | 31"]);
  expect(slide(file)).toMatch(/\| \{(?!qq1rr2)[a-z0-9]+\} July \| \{(?!ss3tt4)[a-z0-9]+\} 23 \|/u);
});

it("reads a row whose anchors are mistyped as the row it was, with the words it has now", async () => {
  const file = await bales();
  const off = (l: string): string => l.replace(/\{([a-z0-9]{5})([a-z0-9])\}/gu, (_, a: string, b: string) => `{${a}${b === "q" ? "w" : "q"}}`).replace("19", "20");
  const was = /^ *\|.* June \|.*$/mu.exec(slide(file))?.[0] ?? "";
  writeFileSync(slidePath(file, 2), slide(file).replace(was, off(was)));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text).not.toContain("row deleted");
  expect(rowsOf(file)).toEqual(["Month | Bales", "May | 14", "June | 20"]);
  expect(slide(file)).toContain(was.replace("19", "20"));
});
