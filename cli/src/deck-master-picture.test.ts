// A logo on every slide is one line of master.md, on the slide masters alone, and is changed or taken off there.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import type { PieceModel } from "@agentic-office/service/core/pml";
import { afterAll, afterEach, describe, expect, it, test } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { masterPictureOn, wordsBoxOn } from "./testing/deck-ink.ts";
import { generatedDeck } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { bandPng, framedSquarePng } from "./testing/png.ts";

describe("the line", () => {
  afterAll(removeCopies);

  /** Saved by LibreOffice, a master a layout. */
  const MANY = join(import.meta.dirname, "testing/libreoffice-masters.pptx");

  const LINE = "picture · x 12.00 y 0.10 w 0.60 h 0.30: logo.png\n  alt: Depot logo\n";

  const masterMd = (file: string): string => join(`${file}.ao`, "master.md");

  const read = (file: string): string => readFileSync(masterMd(file), "utf8");

  const logo = (file: string, name = "logo.png"): void =>
    writeFileSync(join(dirname(file), name), framedSquarePng(40, 4, 35));

  /** `line` put above the first `##`, which is every master's part of the file. */
  function onEvery(file: string, line: string): void {
    writeFileSync(masterMd(file), read(file).replace(/^## /mu, () => `${line}\n## `));
  }

  const plans = async (): Promise<string> => {
    const file = await deckOf("depot.pptx", [pointSlide("Van routes"), pointSlide("Depot hours")]);
    logo(file);
    return file;
  };

  /** Each master's pictures, and the media part each shows. */
  const pictures = (file: string): { alt: string | null; media: string | null; box: PieceModel["box"] }[][] =>
    savedDeck(file).deck.masters.map((m) =>
      m.shapes
        .filter((p) => p.kind === "picture")
        .map((p) => ({ alt: p.alt, media: p.picture?.media ?? null, box: p.box })),
    );

  const inch = (v: number): number => Math.round((v / 914_400) * 100) / 100;

  describe("a picture line in master.md", () => {
    test("above the first ## puts the picture on the master, and no slide's file holds it", async () => {
      const file = await plans();
      expect(read(file)).toMatch(/^## master ".+" · slides 1-3$/mu);
      onEvery(file, LINE);
      const saved = await ao("save", file);
      expect(saved).toMatchObject({ exit: 0 });
      const [own] = pictures(file);
      expect(own).toHaveLength(1);
      // At its own aspect, a square, inside the box asked and centred there.
      const box = own?.[0]?.box;
      expect([inch(box?.x ?? 0), inch(box?.y ?? 0), inch(box?.w ?? 0), inch(box?.h ?? 0)]).toEqual([
        12.15, 0.1, 0.3, 0.3,
      ]);
      expect(own?.[0]?.alt).toBe("Depot logo");
      const { deck } = savedDeck(file);
      expect(deck.slides.flatMap((s) => s.pieces.filter((p) => p.kind === "picture"))).toEqual([]);
      // The piece's own line now stands there with its anchor and box, above the first ##.
      expect(read(file).split("\n## ")[0]).toMatch(
        /^\{[a-z0-9]{6}\} picture "logo\.png" · x 12\.15 y 0\.10 w 0\.30 h 0\.30\n {2}alt: Depot logo$/mu,
      );
    });

    test("moves, sizes, takes another alt text and goes with its line, on every master at once", async () => {
      const file = copied(MANY, "masters.pptx");
      await ao("open", file);
      logo(file);
      onEvery(file, LINE);
      await ao("save", file);
      const parts = new Set(pictures(file).flat().map((p) => p.media ?? ""));
      writeFileSync(
        masterMd(file),
        read(file)
          .replace(/(\{[a-z0-9]+\} picture .*?) · x .*/u, "$1 · x 0.20 y 0.10 w 0.40 h 0.40")
          .replace("alt: Depot logo", "alt: The depot's mark"),
      );
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      for (const own of pictures(file)) {
        const p = own.find((x) => x.alt === "The depot's mark");
        expect([inch(p?.box.x ?? 0), inch(p?.box.y ?? 0), inch(p?.box.w ?? 0)]).toEqual([0.2, 0.1, 0.4]);
      }
      writeFileSync(masterMd(file), read(file).replace(/^\{[a-z0-9]+\} picture .*\n {2}alt: The depot's mark\n/mu, ""));
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      expect(pictures(file).flat().filter((p) => p.alt === "The depot's mark")).toEqual([]);
      // The image goes with the last picture that showed it.
      const { xml } = savedDeck(file);
      expect(parts.size).toBe(1);
      expect(xml("/[Content_Types].xml" as never)).not.toContain([...parts][0]);
    });

    test("ao undo takes it off again", async () => {
      const file = await plans();
      const before = readFileSync(file);
      onEvery(file, LINE);
      await ao("save", file);
      expect(await ao("undo", file)).toMatchObject({ exit: 0 });
      expect(readFileSync(file).equals(before)).toBe(true);
    });
  });

  describe("a line master.md does not take", () => {
    const refused = async (line: string, why: RegExp): Promise<string> => {
      const file = await plans();
      onEvery(file, line);
      const saved = await ao("save", file);
      expect(saved).toMatchObject({ exit: 1 });
      expect(saved.text).toMatch(why);
      expect(pictures(file).flat()).toEqual([]);
      return file;
    };

    test("a picture with no box, no alt text, or no file beside the deck stays as typed, and its refusal says what to write", async () => {
      const file = await refused("picture: logo.png\n  alt: Depot logo\n", /`picture · x \d.*: logo\.png`, then `alt:`/u);
      expect(read(file).split("\n## ")[0]).toContain("picture: logo.png\n  alt: Depot logo\n");
      await refused("picture · x 1.00 y 0.10 w 0.30 h 0.30: logo.png\n", /a description of the picture/u);
      await refused("picture · x 1.00 y 0.10 w 0.30 h 0.30: none.png\n  alt: Depot logo\n", /none\.png/u);
    });

    test("words for every slide are sent to deck.md's footer, and a slide's own picture line to its image file", async () => {
      await refused("text box · x 1.00 y 0.10 w 3.00 h 0.30: Draft\n", /deck\.md's `footer:`/u);
      await refused('{a1b2c3} picture "Picture 4" · x 1.00 y 0.10 w 0.30 h 0.30\n', /no piece of a master/u);
    });

    test("a master the deck has none of is named with those it has, and nothing under it is written", async () => {
      const file = await plans();
      writeFileSync(masterMd(file), `${read(file)}\n## master "Cover"\n${LINE}`);
      const saved = await ao("save", file);
      expect(saved).toMatchObject({ exit: 1 });
      expect(saved.text).toMatch(/no master "Cover": its masters are "/u);
      expect(pictures(file).flat()).toEqual([]);
      expect(read(file)).toContain(`## master "Cover"\n${LINE}`);
    });
  });
});

describe("typed elsewhere", () => {
  afterAll(removeCopies);

  const read = (file: string, name: string): string => readFileSync(join(`${file}.ao`, name), "utf8");

  const pictures = (file: string): (string | null)[] =>
    savedDeck(file).deck.masters.flatMap((m) => m.shapes.filter((p) => p.kind === "picture").map((p) => p.alt));

  async function deck(): Promise<string> {
    const file = await deckOf("depot.pptx", [pointSlide("Van routes"), pointSlide("Depot hours")]);
    writeFileSync(join(dirname(file), "logo.png"), framedSquarePng(40, 4, 35));
    return file;
  }

  /** `text` put above the first `##` of master.md. */
  const onMasters = (file: string, text: string): void =>
    writeFileSync(join(`${file}.ao`, "master.md"), read(file, "master.md").replace(/^## /mu, () => `${text}\n\n## `));

  describe.each(["deck.md", "theme.md"])("a picture typed in %s", (name) => {
    test("is refused with its own lines for master.md, which put it on every slide", async () => {
      const file = await deck();
      writeFileSync(
        join(`${file}.ao`, name),
        `${read(file, name)}picture · x 10.40 y 6.80 w 0.50 h 0.50: logo.png\n  alt: Depot logo\n`,
      );
      const saved = await ao("save", file);
      expect(saved).toMatchObject({ exit: 1 });
      // One refusal, not one for each line.
      expect(saved.text.match(/^- .*read only|^- .*is ao's own|^- .*master\.md, above/gmu)).toHaveLength(1);
      const [, line = "", alt = ""] =
        /master\.md, above its first `##`: write `(picture · .*?)` there, with `( {2}alt: .*?)` under it/u.exec(saved.text) ?? [];
      expect([line, alt]).toEqual(["picture · x 10.40 y 6.80 w 0.50 h 0.50: logo.png", "  alt: Depot logo"]);
      onMasters(file, `${line}\n${alt}`);
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      expect(pictures(file)).toEqual(["Depot logo"]);
    });
  });
});

describe("a mark in the picture", () => {
  afterEach(removeCopies);

  describe("words over what a master draws", () => {
    it("names where the words' ink meets the drawing's ink, not the drawing's whole frame", async () => {
      const bytes = masterPictureOn(generatedDeck("briefing.6"), bandPng(200, 100, 40, 160));
      const words = "Words by the band reaching the mark";
      const file = written("Deck.pptx", wordsBoxOn(bytes, 1, { x: 8, y: 6.4 }, 0, words));
      await ao("open", file);
      const line = readFileSync(slidePath(file, 1), "utf8")
        .split("\n")
        .find((l) => l.endsWith(`: ${words}`));
      const m =
        /· words over the master's picture, where the inks meet at x (\d+\.\d\d) y (\d+\.\d\d) w (\d+\.\d\d) h (\d+\.\d\d),/u.exec(
          line ?? "",
        );
      const [x, y, w, h] = [m?.[1], m?.[2], m?.[3], m?.[4]].map(Number);
      expect({
        // The mark's left edge, 160 of 200 columns across the picture; the picture's top; the line's foot.
        from: [x, y, h],
        // Within the words, which end short of the picture's right edge.
        within: (w ?? 0) > 0 && (x ?? 0) + (w ?? 0) <= 13.33,
      }).toEqual({ from: [10.66, 6.5, 0.25], within: true });
    });
  });
});
