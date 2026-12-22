// A picture's own line in a slide's file, ended with an image file beside the deck: that image stands in the picture's
// frame, at its place in the order, and the old one leaves the file. Read from the saved file's own parts.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { bandPng } from "./testing/png.ts";
import { boxOf, titleOf } from "./testing/small-deck.ts";
import { partTexts } from "./testing/like-deck.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
    ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
    ...{ hlink: "0563C1", folHlink: "954F72" },
  },
  major: "Calibri Light",
  minor: "Calibri",
};
const picture = (name: string, alt: string, w: number, h: number): GPiece => ({ kind: "picture", name, alt, box: box(1, 2, w, h), media: 0 });

/** A slide with one picture under a text box laid on it, open, and beside the deck the image that is to take its place. */
async function deck(it: GPiece, px: readonly [number, number]): Promise<string> {
  const file = written(
    "Quarry.pptx",
    writePptx({
      title: "Quarry",
      theme: THEME,
      sectionTitleSize: 40,
      charts: [],
      media: [{ w: 60, h: 40, bands: ["7FA3B5"], disc: "2E5266" }],
      slides: [{ layout: "Title Only", pieces: [titleOf("The east face"), it, boxOf("Caption", 5.2, "Taken from the gate")] }],
    }),
  );
  writeFileSync(join(dirname(file), "ledge.png"), bandPng(px[0], px[1], 0, px[1]));
  await ao("open", file);
  return file;
}
const pieces = (file: string): { name: string; alt: string | null; box: unknown; crop: unknown }[] =>
  (savedDeck(file).deck.slides[0]?.pieces ?? []).map((p) => ({ name: p.name, alt: p.alt, box: p.box, crop: p.picture?.crop ?? null }));
const images = (file: string): string[] => [...partTexts(file).keys()].filter((n) => n.startsWith("/ppt/media/"));

const asked = (file: string): void => edit(file, 1, /^\{\w+\} picture /u, (l) => `${l}: ledge.png`);

describe("a picture's own line ended with an image file", () => {
  it("puts that image in the picture's frame, cropped to fill it, with the alt text written under it", async () => {
    const file = await deck(picture("Face", "The east face in 2019", 6, 3), [300, 300]);
    const was = pieces(file);
    const old = images(file);
    asked(file);
    edit(file, 1, /^ {2}alt:/u, () => "  alt: The ledge above the pond");
    const said = await ao("save", file);
    expect(said, said.text).toMatchObject({ exit: 0 });
    // A square image in a frame twice as wide as high shows the middle half of its height.
    const half = { l: 0, t: 25_000, r: 0, b: 25_000 };
    expect(pieces(file)).toEqual(was.map((p) => (p.name === "Face" ? { ...p, alt: "The ledge above the pond", crop: half } : p)));
    expect(images(file)).toHaveLength(1);
    expect(images(file)).not.toEqual(old);
    expect(said.text).toContain('picture: ledge.png in its place, its alt text "The ledge above the pond"');
  });

  it("says that the alt text is the old image's where the line under it still has it", async () => {
    const file = await deck(picture("Face", "The east face in 2019", 6, 3), [300, 300]);
    asked(file);
    const { text } = await ao("save", file);
    expect(text).toContain('its alt text still says "The east face in 2019": write what this image shows');
  });

  it("fits a small one, a logo, whole into its frame", async () => {
    const file = await deck(picture("Mark", "Quarry mark", 1, 1), [300, 150]);
    asked(file);
    await ao("save", file);
    const mark = savedDeck(file).deck.slides[0]?.pieces.find((p) => p.name === "Mark");
    expect(mark?.picture?.crop).toEqual({ l: 0, t: 0, r: 0, b: 0 });
    expect([mark?.box?.w, mark?.box?.h]).toEqual([914_400, 457_200]);
  });

  it("names a file that is not beside the deck, and leaves the picture", async () => {
    const file = await deck(picture("Face", "The east face in 2019", 6, 3), [300, 300]);
    const was = pieces(file);
    edit(file, 1, /^\{\w+\} picture /u, (l) => `${l}: ledges.png`);
    const said = await ao("save", file);
    expect(said.exit).toBe(1);
    expect(said.text).toMatch(/ledges\.png/u);
    expect(pieces(file)).toEqual(was);
  });

  it("is a form the guide of a deck with a picture names, and one without does not", async () => {
    const guide = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
    const form = "- A picture's own line ended with `: photo.png` puts that image in its place.";
    expect(guide(await deck(picture("Face", "The east face in 2019", 6, 3), [300, 300]))).toContain(form);
    expect(guide(await deck(boxOf("Face", 2, "No picture yet"), [300, 300]))).not.toContain(form);
  });
});
