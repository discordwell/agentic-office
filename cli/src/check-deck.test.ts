// ao check on a deck that something else than ao changed, against the deck as it was: what is gone from the slides that
// stand, what no slide shows as it should any more, and nothing where a change was made as it should be.
import { existsSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { joined, step } from "./testing/flow-chart.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
/** What ao check says of `now` against `old`, a line a finding. */
async function findings(now: Uint8Array, old: Uint8Array | null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Hives, as it was.pptx", old)];
  const file = written("Hives.pptx", now);
  const { exit, text } = await runAo(["check", file, ...against], NO_RENDERER);
  expect(existsSync(`${file}.ao`)).toBe(false);
  const lines = text.split("\n").filter((l) => l.startsWith("- "));
  expect(exit).toBe(lines.length === 0 ? 0 : 1);
  return lines;
}

const slide = (title: string, pieces: readonly GPiece[], notes?: string): GSlide => ({
  layout: "Title Only",
  pieces: [titleOf(title), ...pieces],
  ...(notes === undefined ? {} : { notes: [notes] }),
});
const HONEY = boxOf("Honey", 2, "Nine jars a hive, sold at the gate");
const WAX = boxOf("Wax", 4, "Wax goes to the candle maker in the lane");
const BACK = "Put it back from the file as it was, or say in your reply that it went.";

describe("ao check on a deck against the deck as it was", () => {
  it("names a box and notes gone from a slide that stands, and not a slide taken out whole", async () => {
    const [honey, wax, frames] = [slide("Honey", [HONEY]), slide("Wax", [WAX, boxOf("Scale", 5, "Weighed on the shop's own scale")], "Say who buys it."), slide("Frames", [boxOf("Frames", 3, "Forty frames, all of ash")])];
    const old = smallDeck("Hives", [honey, wax, frames]);
    expect(await findings(smallDeck("Hives", [honey, wax]), old)).toEqual([]);
    expect(await findings(smallDeck("Hives", [honey, slide("Wax", [WAX]), frames]), old)).toEqual([
      `- slide 2 "Wax": the text box "Weighed on the shop's own scale" and the speaker notes "Say who buys it." are gone. Put them back from the file as it was, or say in your reply that they went.`,
    ]);
  });

  it("takes words that stand in another piece of the slide now, and dots, for moved on purpose", async () => {
    const dot = (name: string, y: number): GPiece => ({ kind: "shape", name, geom: "ellipse", box: box(1, y, 0.3, 0.3) });
    const old = smallDeck("Hives", [slide("Honey", [boxOf("Ready", 3, "Ready for sale"), dot("One", 4), dot("Two", 5), dot("Three", 6)])]);
    expect(await findings(smallDeck("Hives", [slide("Honey", [boxOf("All", 3, "Nine jars, ready for sale at the gate on Sunday")])]), old)).toEqual([]);
  });

  it("names words that run over other words now, with the place in inches, and not those that did before", async () => {
    const low = boxOf("Wax", 3.4, "Wax goes to the candle maker in the lane");
    const over = boxOf("Wax", 2.1, "Wax goes to the candle maker in the lane");
    const deck = (wax: GPiece): Uint8Array => smallDeck("Hives", [slide("Honey", [HONEY, wax])]);
    expect(await findings(deck(over), deck(low))).toEqual([
      '- slide 1, text box "Wax goes to the candle maker in the lane": it runs over the text box "Nine jars a hive, sold at the gate", 3.26 × 0.20 in of it. Set its top at 2.30 in, not 2.10 in.',
    ]);
    expect(await findings(smallDeck("Hives", [slide("Honey for sale", [HONEY, over])]), deck(over))).toEqual([]);
  });

  it("names like faults in one line, with the slides the others are on", async () => {
    const deck = (y: number): Uint8Array => smallDeck("Hives", ["Honey", "Wax", "Frames"].map((title) => slide(title, [HONEY, boxOf("Price", y, `${title} by the pound`)])));
    expect(await findings(deck(2.1), deck(4))).toEqual([
      expect.stringMatching(/^- slide 1, text box "Honey by the pound": it runs over .* 2 more like it: slide 2, slide 3\.$/u),
    ]);
  });

  it("names an arrow left with nothing at its end", async () => {
    const chart = (...pieces: GPiece[]): Uint8Array => smallDeck("Hives", [slide("From comb to jar", pieces)]);
    const old = chart(step("Cut", 1, 3), step("Spin", 5, 3), joined("Cut", "Spin", [2.6, 3.4, 2.4, 0]));
    const cut = partsRewritten(old, (d) => d.slides.map((s) => s.part), (xml) => xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*name="Spin"[\s\S]*?<\/p:sp>/u, ""));
    expect(await findings(cut, old)).toEqual([
      '- slide 1 "From comb to jar": the text box "Spin" is gone. ' + BACK,
      '- slide 1 "From comb to jar": an arrow ends in nothing, as the piece it joined is gone. Lead it to another piece, or delete it.',
    ]);
  });

  it("names a typeface set for Latin letters alone on Chinese words", async () => {
    const said = "蜂蜜在门口出售";
    const deck = (look: Omit<GRun, "text">): Uint8Array => smallDeck("Hives", [slide("Honey", [boxOf("Honey", 2, said, look)])]);
    const lines = await findings(deck({ font: "SimHei" }), deck({}));
    expect(lines).toEqual([
      `- slide 1 "Honey": "${said}" is set in SimHei for Latin letters only, and shows in the deck's own typeface. Set the run's East Asian typeface too: <a:ea typeface="SimHei"/> beside its <a:latin>.`,
    ]);
  });

  it("names a place left empty in a deck no earlier one is known of", async () => {
    expect(await findings(smallDeck("Hives", [{ layout: "Title and Content", pieces: [titleOf("Honey"), contentOf([""])] }]), null)).toEqual([
      "- slide 1, content: an empty placeholder, which a viewer sees as a gap. Write its words, or delete it.",
    ]);
  });
});
