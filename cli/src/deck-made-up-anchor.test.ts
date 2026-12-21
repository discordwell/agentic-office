// A new line headed by an anchor no piece or slide of the deck has is refused with what to do: a new line has no
// anchor, so deleting the made-up one lets the save make the piece or slide and give it its own.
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

it("tells a new piece's line headed by a made-up anchor to delete it, and the line then adds the piece", async () => {
  const file = await deck("Seabird colony.pptx");
  pieceAdded(file, 2, `{qv7kx2} ${BOX}`);
  const refused = await ao("save", file);
  expect(refused.text).toContain(
    "not written: {qv7kx2} is not a piece of this deck: a new piece's line has no anchor: delete `{qv7kx2} ` and the save gives it one",
  );
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace("{qv7kx2} ", ""));
  const saved = await ao("save", file);
  expect(saved.text).toContain('a text box added: "Kittiwakes nested on the ledges."');
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{[a-z0-9]+\} text box · .*: Kittiwakes nested/mu);
});

it("tells a new slide's head line with a made-up anchor the same", async () => {
  const file = await deck("Seabird colony two.pptx");
  const path = join(`${file}.ao`, "slides", "03-fulmars.md");
  writeFileSync(path, '# {qv7kx3} slide · layout "Title Only"\ntitle: Fulmars and razorbills\n');
  const refused = await ao("save", file);
  expect(refused.text).toContain(
    "not written: {qv7kx3} is no slide of this deck: a new slide's head line has no anchor: delete `{qv7kx3} ` and the save gives it one",
  );
  writeFileSync(path, readFileSync(path, "utf8").replace("{qv7kx3} ", ""));
  const saved = await ao("save", file);
  expect(saved.text).toContain('slide added from layout "Title Only": "Fulmars and razorbills"');
});
