// A picture's line with one side changed: a picture at its image's shape keeps it, the other side follows and the
// receipt gives both as the file holds them; a stretched one takes the box its line has, which is how one new side puts
// it right. Either way it stays at the x its line gives.
import { rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const PICTURE = /^\{[a-z0-9]+\} picture /u;

/** A deck whose slide 1 holds a square image at x 2.00 y 2.20, `box` its sides. */
async function deck(name: string, box: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(dirname(file), "jam.png"), framedSquarePng(80, 20, 60));
  pieceAdded(file, 1, "picture · x 2.00 y 2.20 w 3.00 h 3.00: jam.png\n  alt: Medlar jam");
  expect((await ao("save", file)).exit).toBe(0);
  if (box !== "w 3.00 h 3.00") {
    sides(file, box);
    expect((await ao("save", file)).exit).toBe(0);
  }
  return file;
}

const sides = (file: string, box: string): void =>
  edit(file, 1, PICTURE, (l) => l.replace(/w [\d.]+ h [\d.]+/u, box));

const pictureNow = async (file: string): Promise<string> =>
  (await reread(file, 1)).split("\n").find((l) => PICTURE.test(l)) ?? "";

it("gives a stretched picture the one side its line changes and keeps the other", async () => {
  const wide = await deck("Medlar jam wide.pptx", "w 7.50 h 3.00");
  sides(wide, "w 3.00 h 3.00");
  const s = await ao("save", wide);
  expect(s.exit).toBe(0);
  expect(s.text).toMatch(/\} sized to w 3\.00 h 3\.00$/mu);
  expect(await pictureNow(wide)).toContain("x 2.00 y 2.20 w 3.00 h 3.00");
  expect(await reread(wide, 1)).not.toContain("stretched");

  const flat = await deck("Medlar jam flat.pptx", "w 4.00 h 1.60");
  sides(flat, "w 4.00 h 4.00");
  expect((await ao("save", flat)).text).toMatch(/\} sized to w 4\.00 h 4\.00$/mu);
  expect(await pictureNow(flat)).toContain("x 2.00 y 2.20 w 4.00 h 4.00");
});

it("keeps the shape of a picture whose line changes one side, and says the side that followed", async () => {
  const file = await deck("Medlar jam square.pptx", "w 3.00 h 3.00");
  sides(file, "w 4.20 h 3.00");
  const wider = await ao("save", file);
  expect(wider.exit).toBe(0);
  expect(wider.text).toMatch(/\} sized to w 4\.20 and h 4\.20 with it, as the picture keeps its shape$/mu);
  expect(await pictureNow(file)).toContain("x 2.00 y 2.20 w 4.20 h 4.20");
  sides(file, "w 4.20 h 2.00");
  const lower = await ao("save", file);
  expect(lower.text).toMatch(/\} sized to h 2\.00 and w 2\.00 with it, as the picture keeps its shape$/mu);
  expect(await pictureNow(file)).toContain("x 2.00 y 2.20 w 2.00 h 2.00");
});
