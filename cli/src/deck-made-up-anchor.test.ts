// A new piece's line headed by an anchor no piece of the deck has makes the piece, which gets an anchor of its own, and
// the save says so. A new slide's head line with one is read without it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BOX = "text box · x 0.90 y 2.00 w 11.50 h 1.00 · text 24 pt: Kittiwakes nested on the ledges.";

async function deck(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "slides", "02-seabirds.md"), '# slide · layout "Title Only"\ntitle: Seabird colony\n');
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

it("adds the piece of a new line headed by a made-up anchor, under an anchor of its own", async () => {
  const file = await deck("Seabird colony.pptx");
  pieceAdded(file, 2, `{qv7kx2} ${BOX}`);
  const saved = await ao("save", file);
  expect(saved.text).toContain('a text box added: "Kittiwakes nested on the ledges."');
  expect(saved.text).toContain("{qv7kx2} is no anchor of this deck: read as the name of a new piece, which gets an anchor of its own");
  expect(saved.exit).toBe(0);
  const shown = readFileSync(slidePath(file, 2), "utf8");
  expect(shown).toMatch(/^\{[a-z0-9]+\} text box · .*: Kittiwakes nested/mu);
  expect(shown).not.toContain("qv7kx2");
});

it("adds a new slide whose head line has a made-up anchor", async () => {
  const file = await deck("Seabird colony two.pptx");
  const path = join(`${file}.ao`, "slides", "03-fulmars.md");
  writeFileSync(path, '# {qv7kx3} slide · layout "Title Only"\ntitle: Fulmars and razorbills\n');
  const saved = await ao("save", file);
  expect(saved.text).toContain('slide added from layout "Title Only": "Fulmars and razorbills"');
  expect(saved.text).toMatch(/\{qv7kx3\} is no slide of this deck: read as a new slide, now \{[a-z0-9]+\}/u);
});
