// ao check on bullets as a script leaves them: a number or a second bullet typed behind the one the box draws, and a
// second line that starts under the bullet.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPara, type GPiece } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const deck = (...pieces: GPiece[]): Uint8Array => smallDeck("Ferry", [{ layout: "Title and Content", pieces: [titleOf("Fares"), ...pieces] }]);
const list = (...lines: string[]): Uint8Array => deck(contentOf(lines));
const FARES = ["1. Adults pay four pounds", "2. Children ride free", "3. Bikes go for a pound"];

describe("ao check on a mark typed behind the one a box draws", () => {
  it("names the numbers once, with how many lines have them", async () => {
    const line =
      '- slide 1: 3 lines have two marks before the words, the bullet the box draws and a number typed behind it: "• 1. Adults pay four pounds". Take the typed numbers out and let the list number its lines (<a:buAutoNum type="arabicPeriod"/>, with marL="342900" indent="-342900" to hold the numbers), or take its bullets off (<a:buNone/>).';
    expect(await checkLines(list(...FARES))).toEqual([line]);
    expect(await checkLines(list(...FARES), list("Adults pay four pounds"))).toEqual([line]);
    expect(await checkLines(list(...FARES, "Pay on board"), list(...FARES))).toEqual([]);
  });

  it("says nothing of a deck that had them before, though a line put in counts the others on", async () => {
    const more = ["1. Adults pay four pounds", "2. Dogs go for a pound", "3. Children ride free", "4. Bikes go for a pound"];
    expect(await checkLines(list(...more), list(...FARES))).toEqual([]);
  });

  it("names a bullet typed behind a bullet", async () => {
    expect(await checkLines(list("• Adults pay four pounds", "Children ride free"))).toEqual([
      '- slide 1: a line has two marks before the words, the bullet the box draws and a bullet typed behind it: "• • Adults pay four pounds". Take the typed one out.',
    ]);
  });

  it("names one dash typed behind a bullet among lines without, and not where the list is a line or two", async () => {
    const fares = ["Adults pay four pounds", "Children ride free"];
    expect(await checkLines(list(...fares, "- Bikes go for a pound"), list(...fares))).toEqual([
      '- slide 1: a line has two marks before the words, the bullet the box draws and a bullet typed behind it: "• - Bikes go for a pound". Take the typed one out.',
    ]);
    expect(await checkLines(list("Adults pay four pounds", "- Bikes go for a pound"))).toEqual([]);
  });

  it.each([
    ["ordinals before one word", ["1. Quartal: 40 Fahrten", "2. Quartal: 60 Fahrten"]],
    ["days of a month", ["1. mai", "17. mai"]],
    ["one number alone", ["3. Kai", "Fähre"]],
  ])("says nothing of %s", async (_, lines) => {
    expect(await checkLines(list(...lines))).toEqual([]);
  });
});

const LONG = "Adults pay four pounds on board and three and a half at the kiosk by the gate";
const beside = (w: number, ...paras: GPara[]): GPiece => ({ kind: "shape", name: "Fares", textBox: true, box: box(1, 2, w, 2), body: { paras } });
const typed: GPara = { runs: [{ text: `•  ${LONG}`, size: 18 }] };
const drawn: GPara = { runs: [{ text: LONG, size: 18 }], bullet: { char: "•" } };
const words = (d: Uint8Array): Uint8Array => partsRewritten(d, (m) => m.slides.map((s) => s.part), (xml) => xml.replace(/<a:pPr(?=[^>]*><a:buFont)/gu, '<a:pPr marL="285750" indent="-285750"'));

describe("ao check on a bullet's second line", () => {
  it("names one that starts under a typed bullet, and under a drawn one with no indent", async () => {
    const said = (much: string, mend: string): string =>
      `- slide 1: the second line of ${much} starts under the bullet, not under the words: "• Adults pay four pounds on board and…". ${mend} a left margin and a negative indent of the same size (marL="285750" indent="-285750"), or use the bullets of the layout's text place.`;
    expect(await checkLines(deck(beside(4, typed)))).toEqual([said("a bullet", 'Take the typed "•" out, give each line a bullet of the list\'s own, and set')]);
    expect(await checkLines(deck(beside(4, drawn, drawn)))).toEqual([said("2 bullets", "Set")]);
  });

  it("says nothing where the words hang, where they take one line, and of what the old deck had", async () => {
    expect(await checkLines(words(deck(beside(4, drawn))))).toEqual([]);
    expect(await checkLines(deck(beside(10, typed)))).toEqual([]);
    expect(await checkLines(deck(beside(4, typed)), deck(beside(4, typed)))).toEqual([]);
    const dearer: GPara = { runs: [{ text: `•  ${LONG.replace("four", "five")}`, size: 18 }] };
    expect(await checkLines(deck(beside(4, dearer)), deck(beside(4, typed)))).toEqual([]);
  });

  it("says nothing of one that stood on a line of its own in the old deck and wraps in a narrower box, and names a new one", async () => {
    const [dogs, dearer] = ["•  Dogs go for a pound", `•  ${LONG.replace("half", "three quarters")}`].map((text): GPara => ({ runs: [{ text, size: 18 }] })) as [GPara, GPara];
    expect(await checkLines(deck(beside(4, dearer, dogs)), deck(beside(10, typed, dogs)))).toEqual([]);
    expect(await checkLines(deck(beside(4, typed, dogs)), deck(beside(10, dogs)))).toEqual([expect.stringMatching(/^- slide 1: the second line of a bullet starts under the bullet/u)]);
  });
});
