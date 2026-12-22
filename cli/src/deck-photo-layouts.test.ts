// A new deck has two layouts that carry a photo to the slide's edges, a cover and a content slide: `picture: gate.png`
// fills the photo's place, cropped to it, and every word and the slide's number stand clear of it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { slideOf } from "./testing/new-deck.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const IN = 914_400;

/** A new deck with a photo beside it. */
async function made(): Promise<string> {
  const file = written("Hollow Lane.pptx", new Uint8Array());
  rmSync(file);
  writeFileSync(join(dirname(file), "gate.png"), framedSquarePng(800, 0, 60));
  expect((await ao("new", file)).exit).toBe(0);
  return file;
}

/** Slide n's one photo, from edge to edge down the slide's right side, with nothing else of the slide on it. */
function photoOf(file: string, n: number): { alt: string | null; ph: string | null } {
  const { pieces } = slideOf(file, n).slide;
  const [pic, ...more] = pieces.filter((p) => p.kind === "picture");
  expect(more).toEqual([]);
  if (pic === undefined) throw new Error("no photo");
  const { x, y, w, h } = pic.box;
  expect([y / IN, h / IN]).toEqual([0, 7.5]);
  expect((x + w) / IN).toBeCloseTo(13.33, 1);
  const { crop } = pic.picture ?? {};
  expect((crop?.l ?? 0) + (crop?.r ?? 0)).toBeGreaterThan(0);
  const others = pieces.filter((p) => p !== pic);
  expect(others.length).toBeGreaterThan(1);
  for (const p of others) expect(p.box.x + p.box.w).toBeLessThan(x);
  return { alt: pic.alt, ph: pic.placeholder?.type ?? null };
}

describe("a layout with a photo's place", () => {
  it("is the cover's in the save that gives the empty first slide that layout, its words and its photo", async () => {
    const file = await made();
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n").filter((l) => !l.includes("⚑"));
    const typed = lines.map((l) => (/\} title · /u.test(l) ? `${l.trimEnd()} A second orchard` : l.replace('"Title Slide"', '"Photo Cover"')));
    const at = typed.findIndex((l) => l.startsWith("notes"));
    typed.splice(at < 0 ? typed.length : at, 0, "picture: gate.png", "  alt: The gate at dusk");
    writeFileSync(path, typed.join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(photoOf(file, 1)).toEqual({ alt: "The gate at dusk", ph: "pic" });
  });

  it("stands beside the words of a new content slide", async () => {
    const file = await made();
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), '# slide · layout "Photo and Content"\ntitle: The slope\ncontent:\n  - It faces the sun\npicture: gate.png\n  alt: The gate\n');
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(photoOf(file, 2)).toEqual({ alt: "The gate", ph: "pic" });
    expect(s.text).not.toContain("⚑");
  });
});
