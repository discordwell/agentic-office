// A changed line the save cannot read is never passed over without a word. A group's member line written under an
// anchor the deck lacks is named not written; a fill written on the line of a shape that draws nothing is its fill;
// a deleted `alt:` line asks for the alt text to go, which the save names when it keeps it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { blankShapeOn, generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose slide 2 is made from `lines`. */
async function deckWith(name: string, lines: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  return file;
}

it("reads a group's member line written under an anchor the deck lacks as the member it stands for", async () => {
  const file = await deckWith("Moor walks.pptx", [
    '# slide · layout "Title and Content"',
    "title: Three walks",
    "content: pieces · row",
    "- heading: Tor",
    "  text: Up to the tor",
    "- heading: Brook",
    "  text: Along the brook",
    "- heading: Wood",
    "  text: Through the wood",
  ]);
  edit(file, 2, /^ {2}\{[a-z0-9]+\} rounded rectangle · /u, (l) =>
    l.replace(/\{[a-z0-9]+\}/u, "{qq0008}"),
  );
  const saved = await ao("save", file);
  expect(saved.text).not.toContain("Not written");
  expect(saved.text).toMatch(/\{qq0008\} is no anchor of this deck and is left out/u);
  expect(saved.text).toMatch(/this line is read as the one it stands for, \{[a-z0-9]+\}/u);
  const lines = (await reread(file, 2)).split("\n").filter((l) => l.includes("rounded rectangle · "));
  expect(lines).toHaveLength(3);
  expect(lines.join("\n")).not.toContain("qq0008");
});

it("writes a fill given on the line of a shape that draws nothing", async () => {
  const file = written("Blank box.pptx", blankShapeOn(generatedDeck("briefing.6"), 4));
  await ao("open", file);
  const box = / · x 1\.00 y 1\.00 w 2\.00 h 1\.00/u;
  edit(file, 4, box, (l) => l.replace(/ · draws nothing[^·:]*/u, " · fill 1F5C8A"));
  const saved = await ao("save", file);
  const line = (await reread(file, 4)).split("\n").find((l) => box.test(l)) ?? "";
  expect({
    said: /filled with 1F5C8A/u.test(saved.text),
    notWritten: /Not written/u.test(saved.text),
    line: / · fill 1F5C8A\b/u.test(line),
  }).toEqual({ said: true, notWritten: false, line: true });
});

it("names a deleted alt line whose alt text the file keeps", async () => {
  const file = await deckWith("Ferry crossings.pptx", [
    '# slide · layout "Title and Content"',
    "title: Ferry crossings",
    "content:",
    "  | Route | Crossings |",
    "  | Isle | 12 |",
    "  alt: Crossings on each ferry route",
  ]);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  writeFileSync(path, lines.filter((l) => l.trim() !== "alt: Crossings on each ferry route").join("\n"));
  const saved = await ao("save", file);
  expect({
    said: /alt text: ""\. Not written/u.test(saved.text),
    nothing: /Nothing to write/u.test(saved.text),
    kept: (await reread(file, 2)).includes("alt: Crossings on each ferry route"),
  }).toEqual({ said: true, nothing: false, kept: true });
});
