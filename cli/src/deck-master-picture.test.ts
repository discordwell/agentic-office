// A logo on every slide is one line in master.md: it goes on the slide masters, so every slide draws it from there, and
// a slide added later too. Read from the saved file itself: each master's own pieces, and the parts they show.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, describe, expect, test } from "vitest";
import type { PieceModel } from "@agentic-office/service/core/pml";
import { ao, edit } from "./testing/deck-folder.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";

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
      /^\{[a-z0-9]{6}\} picture "Picture \d+" · x 12\.15 y 0\.10 w 0\.30 h 0\.30\n {2}alt: Depot logo$/mu,
    );
  });

  test("a deck of several masters gets it on each, from one media part, and a ## line's on that master alone", async () => {
    const file = copied(MANY, "masters.pptx");
    await ao("open", file);
    logo(file);
    logo(file, "mark.png");
    onEvery(file, LINE);
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    const every = pictures(file);
    expect(every.length).toBeGreaterThan(1);
    expect(every.every((m) => m.filter((p) => p.alt === "Depot logo").length === 1)).toBe(true);
    expect(new Set(every.flat().map((p) => p.media)).size).toBe(1);
    // A shape's id counts on from the shapes', not from the ids of the master's list of layouts beside them.
    for (const m of savedDeck(file).deck.masters)
      expect(m.shapes.at(-1)?.fileId).toBeLessThan(1000);
    const label = /^## master "(.+?)"/mu.exec(read(file))?.[1] ?? "";
    writeFileSync(masterMd(file), `${read(file)}\n## master "${label}"\n${LINE.replace("Depot", "Yard")}`);
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    const { deck } = savedDeck(file);
    expect(
      deck.masters.filter((m) => m.shapes.some((p) => p.alt === "Yard logo")).map((m) => m.label),
    ).toEqual([label]);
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

  test("a slide added after it draws it too", async () => {
    const file = await plans();
    onEvery(file, LINE);
    await ao("save", file);
    writeFileSync(join(`${file}.ao`, "slides", "04.md"), pointSlide("Winter tyres"));
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    const { deck } = savedDeck(file);
    const added = deck.slides.at(-1);
    const master = deck.masters.find((m) => m.part === added?.master);
    expect(master?.shapes.some((p) => p.alt === "Depot logo")).toBe(true);
    expect(added?.showMasterShapes).toBe(true);
    expect(master?.layouts.find((l) => l.part === added?.layout)?.showMasterShapes).toBe(true);
  });

  test("a file written anew with the picture's line alone takes nothing off the masters", async () => {
    const file = await plans();
    onEvery(file, LINE);
    await ao("save", file);
    logo(file, "seal.png");
    writeFileSync(masterMd(file), "picture · x 0.20 y 0.10 w 0.30 h 0.30: seal.png\n  alt: Depot crest\n");
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(pictures(file)[0]?.map((p) => p.alt)).toEqual(["Depot logo", "Depot crest"]);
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

test("the guide names master.md, and an open names what the masters draw there, once they draw something", async () => {
  const file = await plans();
  expect(readFileSync(join(`${file}.ao`, "README.md"), "utf8")).toMatch(
    /In master\.md, .*, one picture line puts a logo on every slide\./u,
  );
  expect((await ao("open", file)).text).not.toContain("master.md, to read");
  onEvery(file, LINE);
  await ao("save", file);
  expect((await ao("open", file)).text).toContain(
    "master.md, to read when you need it: what the slide masters draw under the slides (1 picture).",
  );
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

test("a change beside it on a slide is written in the same save", async () => {
  const file = await plans();
  onEvery(file, LINE);
  edit(file, 2, /\} Van routes$/u, (l) => `${l} in May`);
  const saved = await ao("save", file);
  expect(saved).toMatchObject({ exit: 0 });
  expect(saved.text).toContain("2 changes written");
  expect(pictures(file)[0]).toHaveLength(1);
  expect(existsSync(masterMd(file))).toBe(true);
});
