// A picture's line names its file and its place, and the slide shows that image there, whole or cropped to a place
// made for it.
import { mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partBytes } from "@agentic-office/service/core";
import { afterAll, afterEach, describe, expect, it, test } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { slideOf } from "./testing/new-deck.ts";
import { bandPng, framedSquarePng } from "./testing/png.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

const IN = 914_400;

describe("by its file's name", () => {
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
});

describe("with no box", () => {
  afterEach(removeCopies);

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
  });
});

describe("in a layout's picture place", () => {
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
});

describe("to the slide's edges", () => {
  afterEach(removeCopies);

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
  });
});

describe("with no words for who cannot see it", () => {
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
});

describe("beside a new deck", () => {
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
  });
});

describe("several in one save", () => {
  afterAll(removeCopies);

  const IMAGES = { "ferry.png": framedSquarePng(40, 4, 35), "tide.png": framedSquarePng(40, 4, 20) };

  /** The media part each slide's picture shows, and the image file with the same bytes. */
  function shown(file: string): { part: string; image: string | undefined }[] {
    const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!o.ok) throw new Error(o.refusal.reason);
    return savedDeck(file).deck.slides.flatMap((s) =>
      s.pieces.flatMap((p) => {
        const part = p.picture?.media ?? null;
        if (part === null) return [];
        const b = partBytes(o.doc, part);
        const image = Object.entries(IMAGES).find(
          ([, bytes]) => b?.ok === true && Buffer.compare(b.bytes, bytes) === 0,
        );
        return [{ part, image: image?.[0] }];
      }),
    );
  }

  test("two images added in one save are each on the slide whose line names it, and the same one twice is one part", async () => {
    const file = await deckOf("ferry.pptx", [
      pointSlide("Ferry stop"),
      pointSlide("Tide table"),
      pointSlide("Winter tyres"),
    ]);
    for (const [name, bytes] of Object.entries(IMAGES)) writeFileSync(join(dirname(file), name), bytes);
    const line = (n: number, name: string): void =>
      pieceAdded(file, n, `picture · x 0.60 y 5.00 w 1.00 h 1.00: ${name}\n  alt: A drawing`);
    line(2, "ferry.png");
    line(3, "tide.png");
    line(4, "ferry.png");
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    const slides = shown(file);
    expect(slides.map((s) => s.image)).toEqual(["ferry.png", "tide.png", "ferry.png"]);
    expect(slides[2]?.part).toBe(slides[0]?.part);
    expect(slides[1]?.part).not.toBe(slides[0]?.part);
  });
});
