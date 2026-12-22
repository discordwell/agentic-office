// A new picture's line with no box, `picture: gate.png` or `right: picture gate.png`, puts the picture in the slide's own
// place for it: whole in a place for any content, and beside or under what already fills that place.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { slideOf } from "./testing/new-deck.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const IN = 914_400;

/** A new deck with a photo beside it, `text` saved as its second slide. */
async function withSlide(text: string): Promise<{ file: string; exit: number; text: string }> {
  const file = written("Hollow Lane.pptx", new Uint8Array());
  rmSync(file);
  writeFileSync(join(dirname(file), "gate.png"), framedSquarePng(800, 0, 60));
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${text}\n`);
  return { file, ...(await ao("save", file)) };
}

interface Shown { x: number; y: number; w: number; h: number; ph: string | null; cut: boolean; alt: string | null }
/** The pictures of slide 2, each with its box in inches. */
const pictures = (file: string): Shown[] =>
  slideOf(file, 2).slide.pieces.flatMap((p) => {
    if (p.picture === null) return [];
    const { crop } = p.picture;
    const inch = (v: number): number => Math.round((v / IN) * 100) / 100;
    return [{ x: inch(p.box.x), y: inch(p.box.y), w: inch(p.box.w), h: inch(p.box.h), ph: p.placeholder?.type ?? null, cut: crop.l + crop.t + crop.r + crop.b > 0, alt: p.alt }];
  });

const TWO = '# slide · layout "Two Content"\ntitle: The slope\nleft:\n  - It faces the sun';

describe("a new picture's line with no box", () => {
  it("puts it whole in the place the line names", async () => {
    const s = await withSlide(`${TWO}\nright: picture gate.png\n  alt: The gate`);
    expect(s.exit, s.text).toBe(0);
    const [pic, ...rest] = pictures(s.file);
    expect(rest).toEqual([]);
    expect(pic).toMatchObject({ w: 4.9, h: 4.9, ph: "obj", cut: false, alt: "The gate" });
    expect(pic?.x).toBeGreaterThan(6.6);
  });

  it("puts it under the words of a slide whose one place they fill, clear of them", async () => {
    const s = await withSlide('# slide · layout "Title and Content"\ntitle: The slope\ncontent:\n  - It faces the sun\npicture: gate.png\n  alt: The gate');
    expect(s.exit, s.text).toBe(0);
    const [pic] = pictures(s.file);
    expect(pic?.y).toBeGreaterThan(2.1);
    expect((pic?.y ?? 0) + (pic?.h ?? 0)).toBeLessThan(6.6);
    expect(s.text).not.toContain("⚑");
  });

  it("puts it in the empty place of a slide that stands, by that place's line or its name", async () => {
    const lines = [
      (l: string): string => (/\} right · /u.test(l) ? `${l.trimEnd().replace(/:$/u, "")}: picture gate.png\n  alt: The gate` : l),
      (l: string): string => (/\} right · /u.test(l) ? `${l}\nright: picture gate.png\n  alt: The gate` : l),
    ];
    for (const to of lines) {
      const s = await withSlide(TWO);
      const path = slidePath(s.file, 2);
      const text = readFileSync(path, "utf8").split("\n").filter((l) => !l.includes("⚑"));
      writeFileSync(path, text.map(to).join("\n"));
      const again = await ao("save", s.file);
      expect(again.exit, again.text).toBe(0);
      expect(pictures(s.file)).toMatchObject([{ w: 4.9, h: 4.9, ph: "obj", alt: "The gate" }]);
    }
  });

  it("stands in the box of the words it is written over", async () => {
    for (const kept of [true, false]) {
      const s = await withSlide(`${TWO}\nright:\n  - It is wet in March`);
      const path = slidePath(s.file, 2);
      const over = readFileSync(path, "utf8").replace(/^(\{\w+\} )right .*\n(?: +.*\n)*/mu, (_, a: string) => `${kept ? a : ""}right: picture gate.png\n  alt: The gate\n`);
      writeFileSync(path, over);
      const again = await ao("save", s.file);
      expect(again.exit, again.text).toBe(0);
      const [pic, ...rest] = pictures(s.file);
      expect(rest).toEqual([]);
      expect(pic?.x).toBeGreaterThan(6.6);
      expect(pic).toMatchObject({ w: 4.9, h: 4.9, cut: false, alt: "The gate" });
      expect(readFileSync(path, "utf8")).not.toMatch(/wet in March|\} right /u);
    }
  });

  it("asks for the words that say what it shows", async () => {
    const bare = await withSlide('# slide · layout "Title and Content"\ntitle: The slope\npicture: gate.png');
    expect(bare.exit).toBe(1);
    expect(bare.text).toContain("a new picture says what it shows");
  });
});
