// A picture put on a slide from a file has the file's name in the deck, and its line shows it, so that which photo is
// which can be read, and two of them change places by their names: each keeps its frame and takes the other's image,
// with the alt text that says what that image shows.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { bandPng } from "./testing/png.ts";

afterEach(removeCopies);

/** A deck whose first slide has the pictures of two files, one wide and one square, the second's in a folder. */
async function deck(): Promise<string> {
  const file = written("Kiln.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const dir = dirname(file);
  writeFileSync(join(dir, "door.png"), bandPng(120, 60, 0, 60));
  writeFileSync(join(dir, "shelf.png"), bandPng(90, 90, 0, 45));
  writeFileSync(join(dir, "flue.png"), bandPng(80, 40, 10, 40));
  pieceAdded(file, 1, "picture · x 1.00 y 2.00 w 4.00 h 2.00: door.png\n  alt: The kiln's door");
  pieceAdded(file, 1, "picture · x 7.00 y 2.00 w 2.00 h 2.00: shelf.png\n  alt: Bowls on a shelf");
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  return file;
}
/** The pictures of slide n: name, alt text, the pixels of the image each shows, its place and whether it is cropped. */
const pictures = (file: string, n = 1): string[] =>
  (savedDeck(file).deck.slides[n - 1]?.pieces ?? []).flatMap((p) => {
    if (p.picture === null || p.box === null) return [];
    const [{ crop, pixels }, { x, w, h }] = [p.picture, p.box];
    const cut = Object.values(crop).some((v) => v !== 0) ? "cropped" : "whole";
    return [`${p.name} · ${p.alt ?? ""} · ${pixels?.w} × ${pixels?.h} · at ${x / 914_400}, ${w / 914_400} by ${h / 914_400} · ${cut}`];
  });
const named = (file: string, from: string, to: string, n = 1): void =>
  edit(file, n, new RegExp(`picture "${from}"`, "u"), (l) => l.replace(`"${from}"`, `"${to}"`));

it("names a picture by its file, on its line and in the deck", async () => {
  const file = await deck();
  expect(pictures(file)).toEqual([
    "door.png · The kiln's door · 120 × 60 · at 1, 4 by 2 · whole",
    "shelf.png · Bowls on a shelf · 90 × 90 · at 7, 2 by 2 · whole",
  ]);
  expect(await reread(file, 1)).toMatch(/picture "door\.png" · x 1\.00 [^]*picture "shelf\.png" · x 7\.00 /u);
});

it("puts two pictures in each other's place where their names are exchanged, each image with its own alt text", async () => {
  const file = await deck();
  // Neither file is needed: the deck holds both images.
  for (const f of ["door.png", "shelf.png"]) rmSync(join(dirname(file), f));
  named(file, "door.png", "x.png");
  named(file, "shelf.png", "door.png");
  named(file, "x.png", "shelf.png");
  const said = await ao("save", file);
  expect(said.text).toMatch(/^Saved [^\n]*: 2 changes written/u);
  expect(said.text).toMatch(/picture: the image of shelf\.png \{\w+\} in its place, its alt text "Bowls on a shelf"/u);
  expect(pictures(file)).toEqual([
    "shelf.png · Bowls on a shelf · 90 × 90 · at 1, 4 by 2 · cropped",
    "door.png · The kiln's door · 120 × 60 · at 7, 2 by 2 · cropped",
  ]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("takes the image of a file a picture's name is changed to, and names the picture by it", async () => {
  const file = await deck();
  named(file, "shelf.png", "flue.png");
  const said = await ao("save", file);
  expect(said.text).toContain('its alt text still says "Bowls on a shelf": write what this image shows');
  edit(file, 1, /picture "door\.png"/u, (l) => `${l}: flue.png`);
  edit(file, 1, /alt: The kiln's door/u, () => "  alt: The flue");
  await ao("save", file);
  expect(pictures(file)).toEqual([
    "flue.png · The flue · 80 × 40 · at 1, 4 by 2 · whole",
    "flue.png · Bowls on a shelf · 80 × 40 · at 7, 2 by 2 · cropped",
  ]);
});

it("takes the file a new picture's line names in its quotes, and says which it does not find", async () => {
  const file = await deck();
  const lines = 'picture "flue.png" · x 1.00 y 4.60 w 2.00 h 1.00\n  alt: The flue\npicture "Stack" · x 4.00 y 4.60 w 2.00 h 1.00: flue.png\n  alt: The stack';
  writeFileSync(slidePath(file, 1), `${readFileSync(slidePath(file, 1), "utf8").trimEnd()}\n${lines}\n`);
  expect((await ao("save", file)).text).not.toMatch(/ot written/u);
  expect(pictures(file).slice(2)).toEqual([
    "flue.png · The flue · 80 × 40 · at 1, 2 by 1 · whole",
    "Stack · The stack · 80 × 40 · at 4, 2 by 1 · whole",
  ]);
  named(file, "door.png", "doors.png");
  expect((await ao("save", file)).text).toMatch(/doors\.png[^\n]*door\.png/u);
  expect(pictures(file)[0]).toContain("120 × 60");
});
