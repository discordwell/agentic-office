// ao new on a deck in a folder with pictures says in one line which they are, with their sizes, and the layouts that take
// one; in a folder with none it says nothing of them.
import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const photo = framedSquarePng(800, 0, 60);

/** What ao new says of a deck made beside these files. */
async function said(files: Readonly<Record<string, Uint8Array>>): Promise<string> {
  const file = written("Hollow Lane.pptx", new Uint8Array());
  rmSync(file);
  for (const [name, bytes] of Object.entries(files)) {
    mkdirSync(dirname(join(dirname(file), name)), { recursive: true });
    writeFileSync(join(dirname(file), name), bytes);
  }
  const { exit, text } = await ao("new", file);
  expect(exit).toBe(0);
  return text;
}

describe("ao new", () => {
  it("names the pictures beside the deck, the largest first, and the layouts that take one", async () => {
    const text = await said({ "photos/gate.png": photo, "badge.png": framedSquarePng(80, 0, 60), "notes.txt": new Uint8Array(4) });
    const line = text.split("\n")[1] ?? "";
    expect(line).toContain("Pictures here, in pixels: photos/gate.png (800 × 800), badge.png (80 × 80). ");
    expect(line).toContain('"Photo Cover" and "Photo and Content" take one by `picture: photos/gate.png`');
    expect(line).toContain("on slide 1's head line opens the deck with one");
    expect(line).toContain("Any place for content takes one by `content: picture photos/gate.png`");
  });

  it("says nothing of pictures where none is there", async () => {
    expect(await said({ "notes.txt": new Uint8Array(4) })).not.toContain("Pictures here");
  });
});
