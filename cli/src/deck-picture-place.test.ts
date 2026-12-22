// The picture places of a slide's layout take an image by their own line, `picture: pier.png`, on a new slide and on one
// that stands: it fills the place, cropped to it, as PowerPoint fills one. Read from the saved file. A place for a
// diagram or a video takes no words, and its line says what to write in its stead.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { bandPng, framedSquarePng } from "./testing/png.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterAll(removeCopies);

const PLACE = /<p:ph\b(?=[^>]*\bidx="[12]")[^>]*\/>/gu;
/** A deck of one slide whose layouts "Title and Content" and "Two Content" have places of `type` in place of content. */
const deckWith = (type: string): Uint8Array =>
  partsRewritten(
    smallDeck("Pier", [{ layout: "Title Only", pieces: [titleOf("The pier in winter")] }]),
    (d) => d.masters.flatMap((m) => m.layouts.filter((l) => ["Title and Content", "Two Content"].includes(l.name)).map((l) => l.part)),
    (xml) => xml.replace(PLACE, (ph) => `<p:ph type="${type}" idx="${/idx="(\d)"/u.exec(ph)?.[1] ?? "1"}"/>`),
  );

async function opened(name: string, type: string): Promise<string> {
  const file = written(`${name}.pptx`, deckWith(type));
  for (const image of ["pier.png", "gull.png"]) writeFileSync(join(dirname(file), image), framedSquarePng(60, 20, 40));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}
const adds = (file: string, text: string): void => writeFileSync(join(`${file}.ao`, "slides", "02.md"), text);

test("an image on a picture place's line of a new slide fills the place, cropped to it", async () => {
  const file = await opened("Shore", "pic");
  adds(file, '# slide · layout "Title and Content"\ntitle: What the storm left\npicture: pier.png\n  alt: The pier with its end gone\n');
  const saved = await ao("save", file);
  expect(saved.text).not.toContain("ot written");
  const { deck } = savedDeck(file);
  const pieces = deck.slides[1]?.pieces ?? [];
  // The layout's place has no box of its own, so it stands where the master's text does.
  const place = deck.masters[0]?.placeholders.find((p) => p.type === "body")?.box;
  expect(pieces.map((p) => p.placeholder?.type)).toEqual(["title", "pic"]);
  const made = pieces[1];
  expect(made?.alt).toBe("The pier with its end gone");
  expect(made?.box).toEqual(place);
  // A square image over a wide place loses as much above as below, and nothing at its sides.
  const crop = made?.picture?.crop;
  expect([crop?.l, crop?.r]).toEqual([0, 0]);
  expect(crop?.t).toBeGreaterThan(10_000);
  expect(crop?.t).toBe(crop?.b);
});

test("the line of a picture place takes the picture's facts after its file's name, and a box of its own", async () => {
  const file = await opened("Groynes", "pic");
  adds(file, '# slide · layout "Title and Content"\ntitle: In May\npicture: pier.png · crop to fill\n  alt: The pier in May\n');
  writeFileSync(join(`${file}.ao`, "slides", "03.md"), '# slide · layout "Title and Content"\ntitle: In June\npicture: gull.png · x 7.00 y 2.00 w 4.00 h 2.00 · crop to fill · alt "The pier in June"\n');
  expect((await ao("save", file)).text).not.toContain("ot written");
  const [may, june] = [1, 2].map((k) => savedDeck(file).deck.slides[k]?.pieces ?? []);
  expect(may?.map((p) => [p.placeholder?.type, p.alt])).toEqual([["title", null], ["pic", "The pier in May"]]);
  // The place a picture with a box of its own does not stand in is left out.
  expect(june?.map((p) => p.alt)).toEqual([null, "The pier in June"]);
  const box = june?.[1]?.box;
  expect([box?.x, box?.w, box?.h].map((v) => (v ?? 0) / 914_400)).toEqual([7, 4, 2]);
  expect(june?.[1]?.picture?.crop?.t).toBe(25_000);
});

test("a picture whose place shows less than half of it says how much on its line", async () => {
  const file = await opened("Masts", "pic");
  writeFileSync(join(dirname(file), "mast.png"), bandPng(100, 400, 0, 100));
  adds(file, '# slide · layout "Title and Content"\ntitle: The tall mast\npicture: mast.png\n  alt: The mast from its foot\n');
  expect((await ao("save", file)).exit).toBe(0);
  const crop = savedDeck(file).deck.slides[1]?.pieces[1]?.picture?.crop;
  const shown = Math.round((100_000 - (crop?.t ?? 0) - (crop?.b ?? 0)) / 1_000);
  expect(shown).toBeLessThan(50);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(` · cropped to the frame, which shows ${shown}% of its height`);
});

test("each of two picture places takes its own image", async () => {
  const file = await opened("Quays", "pic");
  adds(file, '# slide · layout "Two Content"\ntitle: Before and after\nleft picture: pier.png\n  alt: The pier in May\nright picture: gull.png\n  alt: The pier in June\n');
  expect((await ao("save", file)).text).not.toContain("ot written");
  const two = savedDeck(file).deck.slides[1]?.pieces.filter((p) => p.kind === "picture") ?? [];
  expect(two.map((p) => p.alt)).toEqual(["The pier in May", "The pier in June"]);
  expect((two[0]?.box.x ?? 0) < (two[1]?.box.x ?? 0)).toBe(true);
});

test("an empty picture place of a slide that stands takes an image at the end of its line", async () => {
  const file = await opened("Sands", "pic");
  adds(file, '# slide · layout "Title and Content"\ntitle: What the storm left\n');
  await ao("save", file);
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^\{[a-z0-9]+\} picture · x .*: ?$/mu);
  writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} picture · x .*?):? *$/mu, "$1: pier.png\n  alt: The pier with its end gone"));
  expect((await ao("save", file)).text).not.toContain("ot written");
  expect(savedDeck(file).deck.slides[1]?.pieces.map((p) => p.kind)).toEqual(["text", "picture"]);
});

test("words on the line of a place for a diagram or a video name what to write in its stead", async () => {
  for (const [type, name] of [["dgm", "diagram"], ["media", "media"]] as const) {
    const file = await opened(`Tides ${name}`, type);
    adds(file, `# slide · layout "Title and Content"\ntitle: What the storm left\n${name}: Two boats and a shed\n`);
    const saved = await ao("save", file);
    expect(saved.text).toContain(`the ${name} place is for `);
    expect(saved.text).not.toContain("this call takes");
    expect(savedDeck(file).deck.slides).toHaveLength(2);
    writeFileSync(slidePath(file, 2), readFileSync(slidePath(file, 2), "utf8").replace(new RegExp(`^${name}: .*$`, "mu"), "text box · x 1.00 y 3.00 w 8.00 h 0.60: Two boats and a shed"));
    expect((await ao("save", file)).text).not.toContain("ot written");
  }
});
