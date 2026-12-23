// ao check on words set not to wrap that run out at the sides of their shape.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { editedPart } from "./testing/book-part.ts";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const LONG = "The ferry leaves the north pier at seven";
const card = (text: string, w: number, more: { readonly fill?: { readonly rgb: string }; readonly wrap?: "none" }): GPiece => ({
  ...{ kind: "shape", name: "Card", geom: "rect", box: box(1, 2.5, w, 0.8), ...(more.fill === undefined ? {} : { fill: more.fill }) },
  body: { paras: [{ runs: [{ text, size: 18 }] }], ...(more.wrap === undefined ? {} : { wrap: more.wrap }) },
});
const deck = (...pieces: GPiece[]): Uint8Array => smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Fares"), ...pieces] }]);
const FILL = { rgb: "E6EEF2" };

describe("ao check on words wider than their shape", () => {
  it("names those that do not wrap, with the width that holds them", async () => {
    const out = deck(card(LONG, 2.5, { fill: FILL, wrap: "none" }));
    const line = expect.stringMatching(/^- slide 1: the words "The ferry leaves the north pier at seven" run out at the sides of the shape they stand in\. Let them wrap in it, or make it [45]\.\d in wide\.$/u);
    expect(await checkLines(out)).toEqual([line]);
    expect(await checkLines(out, deck(card("The ferry", 2.5, { fill: FILL, wrap: "none" })))).toEqual([line]);
    expect(await checkLines(out, out)).toEqual([]);
  });

  it("offers no wrap where the shape is too low for it and no width that a piece beside it takes, and is silent after either way it names", async () => {
    const low = (w: number, h: number, wrap?: "none"): GPiece => ({ ...card(LONG, w, { fill: FILL, ...(wrap === undefined ? {} : { wrap }) }), box: box(1, 2.5, w, h) }) as GPiece;
    const next: GPiece = { ...{ kind: "shape", name: "Next", geom: "rect", box: box(3.8, 2.5, 2, 0.45), fill: { rgb: "1F4E79" } }, body: { paras: [] } };
    const numberIn = (said: string | undefined, is: RegExp): number => {
      expect(said).toMatch(is);
      return Number(is.exec(said ?? "")?.[1]);
    };
    const [free] = await checkLines(deck(low(2.5, 0.45, "none")));
    const w = numberIn(free, /stand in\. Make it (\d\.\d) in wide, or let them wrap in it and make it \d\.\d\d in high\.$/u);
    expect(await checkLines(deck(low(w, 0.45, "none")))).toEqual([]);
    const [beside] = await checkLines(deck(low(2.5, 0.45, "none"), next));
    const h = numberIn(beside, /stand in\. Let them wrap in it and make it (\d\.\d\d) in high\.$/u);
    expect(await checkLines(deck(low(2.5, h), next))).toEqual([]);
  });

  it("says nothing of words that keep to it, or of a box that nobody sees", async () => {
    expect(await checkLines(deck(card(LONG, 6, { fill: FILL, wrap: "none" })))).toEqual([]);
    expect(await checkLines(deck(card(LONG, 2.5, { wrap: "none" })))).toEqual([]);
  });

  it("says nothing of words that a camera of their own sets upright", async () => {
    const level = deck(card(LONG, 2.5, { fill: FILL, wrap: "none" }));
    const upright = editedPart(level, "ppt/slides/slide1.xml", (xml) =>
      xml.replace(/(<a:bodyPr\b[^>]*wrap="none"[^>]*)(?:\/>|>[\s\S]*?<\/a:bodyPr>)/u, '$1><a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="5400000"/></a:camera><a:lightRig rig="threePt" dir="t"/></a:scene3d></a:bodyPr>'),
    );
    expect(upright).not.toEqual(level);
    expect(await checkLines(upright)).toEqual([]);
  });
});
