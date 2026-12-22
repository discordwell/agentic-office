// A picture the layouts draw on their slides, the maker's mark of a deck a new one took its look from: master.md names
// it on one line however many layouts draw it, and a save puts another image in its place on all of them, changes its
// alt text or takes it off. Read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, beforeEach, describe, expect, test } from "vitest";
import type { PieceModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { drawnDeck } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, partTexts } from "./testing/like-deck.ts";
import { framedSquarePng } from "./testing/png.ts";

afterAll(removeCopies);

const LINE = /^\{[a-z0-9]+\} picture "Mark" on the layouts "[^\n]+$/mu;
const ALT = "  alt: Ring on a wine square";

describe("a picture the layouts draw", () => {
  let [file, told] = ["", ""];
  beforeEach(async () => {
    file = freeFile("Hives.pptx");
    told = (await ao("new", file, "--like", written("Loom.pptx", drawnDeck()))).text;
    writeFileSync(join(`${file}.ao`, "slides", "01.md"), '# slide · layout "Title and table"\ntitle: Honey by hive\n');
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
  });
  const md = (): string => join(`${file}.ao`, "master.md");
  const text = (): string => readFileSync(md(), "utf8");
  const line = (): string => LINE.exec(text())?.[0] ?? "";
  /** Each layout's pictures, those of a layout that draws none left out. */
  const drawn = (): PieceModel[][] =>
    savedDeck(file).deck.masters.flatMap((m) => m.layouts.map((l) => l.shapes.filter((p) => p.kind === "picture"))).filter((ps) => ps.length > 0);
  const save = async (): Promise<string> => {
    const r = await ao("save", file);
    expect(r).toMatchObject({ exit: 0 });
    return r.text;
  };

  test("is one line, which the new deck's receipt names with its alt text", () => {
    expect(drawn().length).toBeGreaterThan(1);
    expect(text().match(new RegExp(LINE.source, "gmu"))).toHaveLength(1);
    expect(text()).toContain(`${line()}\n${ALT}\n`);
    expect(told).toContain(`- ${/^\{[a-z0-9]+\}/u.exec(line())?.[0] ?? "none"} on the layouts`);
    expect(told).toContain('picture "Mark", alt "Ring on a wine square"');
  });

  test("gives its place to the image its line ends with on every layout, fitted there", async () => {
    const was = drawn();
    writeFileSync(join(dirname(file), "hive.png"), framedSquarePng(60, 10, 49));
    writeFileSync(md(), text().replace(`${line()}\n${ALT}`, `${line()}: hive.png\n  alt: Hill apiary`));
    expect(await save()).toContain("hive.png in its place");
    const now = drawn();
    expect(now.map((ps) => ps.map((p) => [p.alt, p.box]))).toEqual(was.map((ps) => ps.map((p) => ["Hill apiary", p.box])));
    const media = new Set(now.flat().map((p) => p.picture?.media));
    expect(media.size).toBe(1);
    expect(media.has(was[0]?.[0]?.picture?.media)).toBe(false);
    expect(text()).toContain("\n  alt: Hill apiary\n");
  });

  test("takes another alt text and keeps its image", async () => {
    const was = drawn();
    writeFileSync(md(), text().replace(ALT, "  alt: Hill apiary"));
    await save();
    expect(drawn().map((ps) => ps.map((p) => [p.alt, p.picture?.media]))).toEqual(was.map((ps) => ps.map((p) => ["Hill apiary", p.picture?.media])));
  });

  test("comes off every layout with its line, and its image out of the file", async () => {
    writeFileSync(md(), text().replace(`${line()}\n${ALT}\n`, ""));
    expect(await save()).toContain("taken off the layouts that draw it");
    expect(drawn()).toEqual([]);
    expect([...partTexts(file).keys()].filter((n) => n.includes("/media/"))).toEqual([]);
    expect(text()).not.toMatch(LINE);
  });
});
