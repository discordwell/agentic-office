// ao check names a box a script put on a slide, or moved, that misses its place or its look: a little out of the line
// of its row, past the slide's edge, or in the theme's own colour among boxes that have one of their own.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

type Place = readonly [x: number, y: number, w?: number];
const card = (words: string, [x, y, w = 3.4]: Place, filled = true): GPiece => ({
  kind: "shape",
  name: `Card ${words}`,
  geom: "rect",
  box: box(x, y, w, 2),
  ...(filled ? { fill: { rgb: "1F4E79" } } : {}),
  body: { paras: [{ runs: [{ text: words, size: 14 }] }] },
});
const deck = (...cards: readonly GPiece[]): Uint8Array => smallDeck("Club day", [{ layout: "Title Only", pieces: [titleOf("Who does what"), ...cards] }]);
const [SLIP, STORE, LAMPS] = [card("Slip", [0.8, 2.5]), card("Store", [4.8, 2.5]), card("Lamps", [8.8, 2.5])];
const OLD = deck(SLIP, STORE, LAMPS);

async function said(now: Uint8Array, old = OLD): Promise<string[]> {
  const { text } = await runAo(["check", written("Club day.pptx", now), "--against", written("Club day, as it was.pptx", old)], { PATH: "" });
  return text.split("\n").filter((l) => /^- .*\bthe (?:new )?box "/u.test(l));
}

it("names a box that stands a little lower than the row it is in, and not one of another row", async () => {
  expect(await said(deck(SLIP, card("Store", [4.8, 2.62]), LAMPS))).toEqual([
    '- slide 1 "Who does what": the box "Store" stands 0.12 in lower than "Slip" and "Lamps", in whose row it is. Set it level with them.',
  ]);
  expect(await said(deck(SLIP, STORE, LAMPS, card("Keys", [0.9, 4.9])))).toEqual([]);
  expect(await said(deck(SLIP, card("Store", [4.8, 4.8]), LAMPS))).toEqual([]);
});

it("says nothing of a box that stands higher than its row and was given a frame with it, as the one that is favoured is", async () => {
  const framed = (p: GPiece): GPiece => ({ ...p, line: { rgb: "C55A11" } }) as GPiece;
  const raised = card("Store", [4.8, 2.35]);
  expect(await said(deck(SLIP, framed(raised), LAMPS))).toEqual([]);
  expect(await said(deck(framed(SLIP), framed(raised), framed(LAMPS)))).toEqual([expect.stringContaining('the box "Store" stands 0.15 in higher than')]);
});

it("names a new box that stands a little beside the column it is in", async () => {
  const [high, low] = [card("Gate", [0.8, 0.2]), card("Rack", [0.8, 2.4])];
  expect(await said(deck(high, low, card("Keys", [0.95, 4.6])), deck(high, low))).toEqual([
    '- slide 1 "Who does what": the new box "Keys" stands 0.15 in further right than "Gate" and "Rack", in whose column it is. Set it level with them.',
  ]);
});

it("names a coloured box that reaches past the slide's edge, and not one whose frame alone does", async () => {
  expect(await said(deck(SLIP, STORE, card("Lamps", [10.4, 2.5])))).toEqual([
    expect.stringMatching(/^- slide 1 "Who does what": the box "Lamps" reaches 0\.47 in past the slide's right edge, and what is out there shows nowhere\. Move it in, or make the row narrower so that it fits\.$/u),
  ]);
  const bare = (x: number): Uint8Array => deck(SLIP, STORE, card("Lamps", [x, 2.5], false));
  expect(await said(bare(10.4), bare(8.8))).toEqual([]);
  const out = (words: string): Uint8Array => deck(SLIP, card(words, [10.4, 2.5]));
  expect(await said(out("Lamps and keys"), out("Lamps"))).toEqual([]);
});

it("names a new box in the theme's own colour among boxes that have one of their own", async () => {
  const styled = (bytes: Uint8Array): Uint8Array =>
    partsRewritten(bytes, (d) => d.slides.map((s) => s.part), (xml) =>
      xml.replace(/(name="Card Keys"[^]*?<\/p:spPr>)/u, '$1<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="3"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="2"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'),
    );
  expect(await said(styled(deck(SLIP, STORE, LAMPS, card("Keys", [0.8, 4.9], false))))).toEqual([
    `- slide 1 "Who does what": the new box "Keys" has the theme's own colour, where "Slip", "Store" and "Lamps" have one that was set on each of them. Make it from a copy of one of them.`,
  ]);
  expect(await said(deck(SLIP, STORE, LAMPS, card("Keys", [0.8, 4.9])))).toEqual([]);
});

it("names a box beside the slide whose words were changed, and not one that was left as it was", async () => {
  const aside = (words: string): GPiece => ({ ...card(words, [-4, 2.5], false), name: "Aside" });
  const old = deck(SLIP, STORE, aside("Ask Tove about the dues"));
  expect(await said(deck(SLIP, STORE, aside("Ask Marta about the dues")), old)).toEqual([
    '- slide 1 "Who does what": the box "Ask Marta about the dues", whose words were changed, stands wholly off the slide: no viewer sees it, and whoever gets the file reads it. Take it out, or name it in your reply.',
  ]);
  expect(await said(deck(card("Ramp", [0.8, 2.5]), STORE, aside("Ask Tove about the dues")), old)).toEqual([]);
});
