// ao check on pieces that stand on others on purpose: what a wheel holds, a "*" on a card's corner, and an arrow that
// passes the end of a word whose text box is wider than it.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const MEDIA = [{ w: 40, h: 40, bands: ["C55A11"] }];
const deck = (...pieces: GPiece[]): Uint8Array => smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("How a load goes round"), ...pieces] }], MEDIA);
type At = readonly [number, number, number, number];
const words = (name: string, text: string, at: At, size = 14): GPiece => ({ kind: "shape", name, textBox: true, box: box(...at), body: { paras: [{ runs: [{ text, size }] }] } });
const card = (name: string, text: string, at: At): GPiece => ({ kind: "shape", name, geom: "roundRect", box: box(...at), fill: { rgb: "E6EEF2" }, body: { paras: [{ runs: [{ text, size: 14 }] }] } });

describe("ao check on pieces set on others", () => {
  it("says nothing of the pictures that lie on one another in a wheel, and names them where no wheel is", async () => {
    const ring = (name: string, r: number, geom = "ellipse"): GPiece => ({ kind: "shape", name, geom, box: box(6 - r, 4.2 - r, 2 * r, 2 * r), fill: { rgb: "E6EEF2" } });
    const picture = (name: string, x: number, y: number, r: number): GPiece => ({ kind: "picture", name, alt: name, box: box(x - r, y - r, 2 * r, 2 * r), media: 0 });
    const laid = [picture("Arrows", 6, 4.2, 1.2), picture("Quay", 6.3, 4.4, 0.8)];
    expect(await checkLines(deck(ring("Outer", 2.4), ring("Second", 2, "pie"), ring("Inner", 1.6), ...laid))).toEqual([]);
    expect((await checkLines(deck(ring("Outer", 2.4), ...laid))).join()).toContain('it runs over the picture "Arrows"');
  });

  it('says nothing of a "*" on the corner of a card, and names a word that stands so', async () => {
    const on = (text: string): Uint8Array => deck(card("Skiff", "Skiff", [2, 3, 2.4, 0.8]), words("Mark", text, [4.1, 2.8, 0.8, 0.4], 18));
    expect(await checkLines(on("*"))).toEqual([]);
    expect(await checkLines(on("New"))).toEqual([expect.stringContaining('it runs over the rounded rectangle "Skiff"')]);
  });

  it("says nothing of a stamp set askew on a card or a star on its corner, and names a stamp over the card's words or one set straight", async () => {
    const [way, stamp] = [card("Loan", "With a loan", [2, 3, 4, 2.6]), card("Stamp", "Voted down", [3, 5, 2.8, 0.45])] as const;
    const on = (more: GPiece, rot?: number): Uint8Array =>
      partsRewritten(deck(way, more), (d) => d.slides.map((x) => x.part), (x) => (rot === undefined ? `${x} ` : x.replace(new RegExp(`(name="${more.name}"[^]*?<a:xfrm)>`, "u"), `$1 rot="${rot * 60_000}">`)));
    expect(await checkLines(on(stamp, 4))).toEqual([]);
    expect(await checkLines(on({ ...card("Star", "New", [5.4, 2.5, 1.1, 1.1]), geom: "star10" } as GPiece))).toEqual([]);
    expect(await checkLines(on(card("Stamp", "Voted down", [2, 3, 2.8, 0.45]), 4))).toEqual([expect.stringContaining('it hides words of the rounded rectangle "With a loan"')]);
    expect(await checkLines(on(card("Stamp", "Voted down", [3, 5.4, 2.8, 0.45])))).toEqual([expect.stringContaining('"Voted down": it runs')]);
  });

  it("says nothing of a badge set half over the edge of a card, and names one that is not on its middle", async () => {
    const high = (h: number): Uint8Array => deck(card("Loan", "", [2, 3, 4, 2.6]), card("Badge", "Our choice", [3, 2.8, 2, h]), words("Said", "With a loan", [2.2, 4, 3, 0.5]));
    expect(await checkLines(high(0.4))).toEqual([]);
    expect(await checkLines(high(0.8))).toEqual([expect.stringContaining('"Our choice": it runs')]);
  });

  it("says nothing of a bar on the empty cells of a table, and names one on a cell with words or over two rows", async () => {
    const rows = [["Work", "March", "April"], ["Roof", "", ""], ["Floor", "", ""]];
    const on = (x: number, h = 0.4): Uint8Array => deck({ kind: "table", name: "Works", box: box(1, 2, 9, 1.8), rows }, card("Bar", "Slates", [x, 2.7, 2.6, h]));
    expect(await checkLines(on(4.2))).toEqual([]);
    for (const other of [on(1.2), on(4.2, 0.9)]) expect(await checkLines(other)).toEqual([expect.stringContaining('"Slates": it')]);
  });

  it("says nothing of a small picture set into a large one, nor of prints that lie askew on one another, and names one half on another", async () => {
    const picture = (name: string, at: At): GPiece => ({ kind: "picture", name, alt: name, box: box(...at), media: 0 });
    const two = (second: At): Uint8Array => deck(picture("Quay", [1, 2, 6, 4]), picture("Rail", second));
    const askew = (bytes: Uint8Array): Uint8Array => partsRewritten(bytes, (d) => d.slides.map((x) => x.part), (x) => x.replace(/(<p:pic>[^]*?<a:xfrm)>/gu, '$1 rot="240000">'));
    expect(await checkLines(two([4.6, 4.4, 2.2, 1.5]))).toEqual([]);
    expect(await checkLines(askew(two([5, 2.6, 6, 3.6])))).toEqual([]);
    for (const at of [[5, 2.6, 6, 3.6], [1.2, 2.2, 5.6, 3.6]] as const) expect(await checkLines(two(at))).toEqual([expect.stringContaining('it runs over the picture "Quay"')]);
  });

  it("says nothing of a word that lies turned behind every slide, and names it where one slide alone has it", async () => {
    const mark = words("Draft", "DRAFT", [2, 2.6, 7, 1.8], 96);
    const slides = (...has: readonly boolean[]): Uint8Array =>
      partsRewritten(
        smallDeck("Ferry", has.map((is, k) => ({ layout: "Title Only", pieces: [...(is ? [mark] : []), titleOf(`Load ${k + 1}`), card("Skiff", "Skiff", [3, 2.8, 2.4, 1.4])] }))),
        (d) => d.slides.map((x) => x.part),
        (x) => `${x.replace(/(name="Draft"[^]*?<a:xfrm)>/u, '$1 rot="-1500000">')} `,
      );
    expect(await checkLines(slides(true, true))).toEqual([]);
    expect((await checkLines(slides(true, false))).join()).toContain('the text box "DRAFT"');
  });

  it("says nothing of an arrow that passes the end of a word in a wider box, and names one that runs through the word", async () => {
    const between = (x: number, text = "by hand"): Uint8Array =>
      deck(card("Quay", "Quay", [x - 1, 2, 2, 0.6]), card("Loft", "Loft", [x - 1, 5, 2, 0.6]), { kind: "connector", name: "Way", from: "Quay", to: "Loft", sites: [2, 0], box: box(x, 2.6, 0, 2.4) }, words("Said", text, [3, 3.6, 3, 0.4]));
    expect(await checkLines(between(5))).toEqual([]);
    expect(await checkLines(between(3.4))).toEqual([expect.stringContaining('it runs through "by hand"')]);
    expect(await checkLines(between(3.14, "3"))).toEqual([expect.stringContaining('it runs through "3"')]);
  });
});
