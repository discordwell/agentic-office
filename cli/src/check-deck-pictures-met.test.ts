// ao check on a slide's picture that lies on a mark its master draws.
import { afterEach, describe, expect, it } from "vitest";
import { box, pngOf, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { masterPictureOn } from "./testing/deck-ink.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A round mark on white paper, at the slide's top right: it draws from x 11.45 to 12.05. */
const PAPER = pngOf({ w: 60, h: 40, bands: ["FFFFFF"], disc: "14304A" });
const MARK = { x: 11, y: 0.4, w: 1.5, h: 1 };
type At = readonly [number, number, number, number];
const deck = (at: At, mark = MARK, more: readonly GPiece[] = []): Uint8Array => {
  const badge: GPiece = { kind: "picture", name: "Badge", alt: "The mill", box: box(...at), media: 0 };
  const slides = ["Flour", "Bran"].map((t) => ({ layout: "Title Only" as const, pieces: [titleOf(t), boxOf("Said", 3, `${t} by the sack`), ...more, badge] }));
  return masterPictureOn(smallDeck("Mill", slides, [{ w: 40, h: 40, bands: ["C55A11"] }]), PAPER, mark);
};
async function findings(now: Uint8Array, old: Uint8Array | null = null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Mill, as it was.pptx", old)];
  const { text } = await runAo(["check", written("Mill.pptx", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("lies on one"));
}
const HALF: At = [11.75, 0.4, 1, 1];

describe("ao check on a slide's picture and a mark its master draws", () => {
  it("names the slides where one lies on the other and both show", async () => {
    expect(await findings(deck(HALF))).toEqual([
      "- slides 1 and 2: a picture of the slide lies on one that the master draws there, and both show. Move the slide's own clear of it, or take it off where the master has that mark already.",
    ]);
  });

  it.each<[string, Uint8Array, Uint8Array | null]>([
    ["it lies on the mark's white paper alone", deck([12.1, 0.4, 0.8, 0.8]), null],
    ["it hides the mark whole", deck([10.9, 0.3, 1.7, 1.2]), null],
    ["the slide hides the mark under a shape of its own", deck(HALF, MARK, [{ kind: "shape", name: "Panel", geom: "rect", fill: { rgb: "FFFFFF" }, box: box(10.9, 0.2, 2.2, 1.4) }]), null],
    ["the master's picture is a large one", deck([6, 3, 2, 2], { x: 1, y: 1, w: 11, h: 6 }), null],
    ["the old deck has it so", deck(HALF), deck(HALF)],
  ])("is silent where %s", async (_, now, old) => {
    expect(await findings(now, old)).toEqual([]);
  });
});

it("names pictures that meet by the names they have, as they hold no words", async () => {
  const at = (name: string, x: number, w: number): GPiece => ({ kind: "picture", name, alt: `The ${name}`, box: box(x, 3, w, 1), media: 0 });
  const met = smallDeck("Mill", [{ layout: "Title Only", pieces: [titleOf("Flour"), at("Wheel", 1, 1.6), at("Sack", 3, 1.6), at("Scale", 5, 1.6), at("Band", 2, 4)] }], [{ w: 40, h: 40, bands: ["C55A11"] }]);
  const { text } = await runAo(["check", written("Mill.pptx", met)], { PATH: "" });
  expect(text.split("\n").filter((l) => l.includes("runs into"))).toEqual([
    expect.stringMatching(/^- slide 1, the picture "Band": it runs into 3 other pieces: the picture "(?:Wheel|Sack|Scale)", the picture "(?:Wheel|Sack|Scale)" and 1 more\./u),
  ]);
});
