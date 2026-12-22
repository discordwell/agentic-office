// Bullets in a box whose level draws none, a card's or a text box's. A card whose paragraphs have bullets of their own
// is copied by a new line of its kind like any other, each paragraph with its bullet. A bullet typed on a plain line, on
// a new one, in a new text box or before a piece's words is drawn, its words hung off it as far for their size as the
// deck's own list has them, where it stood tight against them or was dropped.
import { box, type GPara, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const plain = (text: string): GPara => ({ runs: [{ text, size: 18 }] });
const listed = (text: string): GPara => ({ ...plain(text), bullet: { char: "•" } });

const card = (paras: readonly GPara[]): GPiece => ({
  kind: "shape",
  name: "Card 2",
  geom: "roundRect",
  fill: { slot: "lt2" },
  box: box(1, 2, 3.6, 1.8),
  body: { paras },
});

/** A slide with one card of `paras`, and a new card of `lines` under its line: the save's answer and the new card. */
async function copiedCard(paras: readonly GPara[], lines: readonly string[]) {
  const pieces = [titleOf("Two dyes"), card(paras)];
  const file = written("dyes.pptx", smallDeck("Two dyes", [{ layout: "Title Only", pieces }]));
  expect((await ao("open", file)).exit).toBe(0);
  pieceAdded(file, 1, ["rounded rectangle · x 6.00 y 2.00 w 3.60 h 1.80", ...lines.map((l) => `  ${l}`)].join("\n"));
  const { exit, text } = await ao("save", file);
  const slide = await reread(file, 1);
  const made = /rounded rectangle · x 6\.00 .*\n((?: {2}.*\n)*)/u.exec(slide)?.[1] ?? "";
  return { exit, text, lines: made.trimEnd().split("\n").map((l) => l.replace(/^ *\{\w+\} /u, "")) };
}

describe("a new line copies a card", () => {
  it("whose second paragraph has a bullet", async () => {
    const { exit, text, lines } = await copiedCard(
      [plain("Dyed red"), listed("Spun forty bobbins")],
      ["Dyed blue", "• Spun sixty bobbins"],
    );
    expect(text).not.toMatch(/no anchor for/u);
    expect(lines).toEqual(["Dyed blue", "• Spun sixty bobbins"]);
    expect(exit).toBe(0);
  });

  it("with two runs of bullets", async () => {
    const { exit, lines } = await copiedCard(
      [listed("Madder"), plain("then"), listed("Two dips"), listed("Dry by noon")],
      ["• Bisque", "then", "• Four dips", "• Dry by dusk"],
    );
    expect(lines).toEqual(["• Bisque", "then", "• Four dips", "• Dry by dusk"]);
    expect(exit).toBe(0);
  });
});

const SLIDE = "/ppt/slides/slide1.xml";

/** The indent of the paragraph that holds `words`, in EMU, and whether it states a bullet; its margin is the same. */
function hangOf(file: string, words: string): number {
  const para = deckPart(file, SLIDE).split("<a:p>").find((x) => x.includes(`>${words}<`)) ?? "";
  const [, marL = "0", indent = "0"] = /<a:pPr marL="(\d+)" indent="-(\d+)"[^>]*>.*<a:buChar char="•"\/>/u.exec(para) ?? [];
  expect(marL).toBe(indent);
  return Number(indent);
}

/** The hang of the deck's body list for each point of its size. */
function listHang(file: string): number {
  const master = deckPart(file, "/ppt/slideMasters/slideMaster1.xml");
  const lvl1 = /<p:bodyStyle>.*?<\/a:lvl1pPr>/su.exec(master)?.[0] ?? "";
  return Number(/ indent="-(\d+)"/u.exec(lvl1)?.[1]) / (Number(/ sz="(\d+)"/u.exec(lvl1)?.[1]) / 100);
}

/** A slide with a card of two plain lines and a text box of one, changed by `change` and saved. */
async function changed(change: (file: string) => void) {
  const pieces = [titleOf("Two dyes"), card([plain("Dyed red"), plain("Spun forty bobbins")]), boxOf("Note 3", 5, "Dry by noon", { size: 12 })];
  const file = written("dyes.pptx", smallDeck("Two dyes", [{ layout: "Title Only", pieces }]));
  expect((await ao("open", file)).exit).toBe(0);
  change(file);
  const { exit, text } = await ao("save", file);
  const slide = await reread(file, 1);
  return { file, exit, text, slide };
}

describe("a bullet typed where the deck draws none is drawn, its words hung off it", () => {
  it("on a card's plain line", async () => {
    const { file, exit, text, slide } = await changed((f) => edit(f, 1, /Spun forty/u, (l) => l.replace("} ", "} • ")));
    expect(text).toMatch(/given its bullet$/mu);
    expect(slide).toMatch(/\} • Spun forty bobbins\n(?! *⚑ bullet)/u);
    expect(hangOf(file, "Spun forty bobbins")).toBe(Math.round(18 * listHang(file)));
    expect(exit).toBe(0);
  });

  it("on a new line under it", async () => {
    const { file, exit, slide } = await changed((f) => edit(f, 1, /Spun forty/u, (l) => `${l}\n  • Four dips`));
    expect(slide).toMatch(/\} • Four dips$/mu);
    expect(hangOf(file, "Four dips")).toBe(Math.round(18 * listHang(file)));
    expect(exit).toBe(0);
  });

  it("on a copy of the card", async () => {
    const lines = "rounded rectangle · x 6.00 y 2.00 w 3.60 h 1.80\n  Dyed blue\n  • Four dips";
    const { file, exit, slide } = await changed((f) => pieceAdded(f, 1, lines));
    expect(slide).toMatch(/\} • Four dips$/mu);
    expect(hangOf(file, "Four dips")).toBe(Math.round(18 * listHang(file)));
    expect(exit).toBe(0);
  });

  it("in a new text box, by line and level, and before a box's words", async () => {
    const boxes = [
      "text box · x 5.00 y 4.00 w 5.00 h 1.60 · text 14 pt",
      "  By the vat",
      "  • Four dips",
      "    • an hour each",
      "text box · x 1.00 y 6.00 w 5.00 h 0.50: • Rinse once",
    ];
    const { exit, slide, file } = await changed((f) => pieceAdded(f, 1, boxes.join("\n")));
    expect(slide).toMatch(/\} By the vat\n {2}\{\w+\} • Four dips\n {4}\{\w+\} • an hour each\n/u);
    expect(hangOf(file, "Four dips")).toBe(Math.round(14 * listHang(file)));
    expect(hangOf(file, "Rinse once")).toBeGreaterThan(0);
    expect(exit).toBe(0);
  });

  it("before a standing box's words, and on lines written in their place", async () => {
    const one = await changed((f) => edit(f, 1, /: Dry by noon/u, (l) => l.replace(": Dry", ": • Dry")));
    expect(one.text).toMatch(/given its bullet$/mu);
    expect(hangOf(one.file, "Dry by noon")).toBe(Math.round(12 * listHang(one.file)));
    expect(one.exit).toBe(0);
    const two = await changed((f) =>
      edit(f, 1, /: Dry by noon/u, (l) => l.replace(": Dry by noon", "\n  • Dry by noon\n  • Wind at dusk")),
    );
    expect(two.slide).toMatch(/\} • Dry by noon\n {2}\{\w+\} • Wind at dusk/u);
    expect(two.exit).toBe(0);
  });
});
