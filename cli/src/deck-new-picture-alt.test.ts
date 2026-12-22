// A new picture's line with no `alt:` under it, or an empty one: refused before anything is written, in words that give
// the line to write, and the picture is placed once that line stands.
import { rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

it("says to write a new picture's alt line, and where, when its line comes without one", async () => {
  const file = written("Quince.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(dirname(file), "quince.png"), framedSquarePng(80, 20, 60));
  pieceAdded(file, 1, "picture · x 2.00 y 2.20 w 3.00 h 3.00: quince.png");
  const bare = await ao("save", file);
  expect(bare.exit).toBe(1);
  expect(bare.text).toMatch(/write `alt: ` and a description on the line under it, two spaces in, as `  alt: /u);

  edit(file, 1, /quince\.png$/u, (l) => `${l}\n  alt:`);
  expect((await ao("save", file)).text).toContain("write `alt: ` and a description on the line under it");

  edit(file, 1, /^ {2}alt:$/u, () => "  alt: A quince cut in half");
  expect((await ao("save", file)).exit).toBe(0);
  expect(await reread(file, 1)).toContain("alt: A quince cut in half");
});
