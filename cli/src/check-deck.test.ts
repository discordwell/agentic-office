// ao check on a deck that something else than ao changed, against the deck as it was: what is gone from the slides that
// stand, what no slide shows as it should any more, and nothing where a change was made as it should be.
import { existsSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import type { PartName } from "@agentic-office/types";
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

describe("ao check on a deck against the deck as it was", () => {
  it("names a box and notes gone from a slide that stands, and not a slide taken out whole", async () => {
    const [honey, wax, frames] = [slide("Honey", [HONEY]), slide("Wax", [WAX, boxOf("Scale", 5, "Weighed on the shop's own scale")], "Say who buys it."), slide("Frames", [boxOf("Frames", 3, "Forty frames, all of ash")])];
    const old = smallDeck("Hives", [honey, wax, frames]);
    expect(await findings(smallDeck("Hives", [honey, wax]), old)).toEqual([]);
    expect(await findings(smallDeck("Hives", [honey, slide("Wax", [WAX]), frames]), old)).toEqual([
      `- slide 2 "Wax": the text box "Weighed on the shop's own scale" and the speaker notes "Say who buys it." are gone.`,
    ]);
  });

  it("names a slide's animations that are gone", async () => {
    const plain = smallDeck("Hives", [slide("Honey", [HONEY])]);
    const effect = `<p:par><p:cTn id="2" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:childTnLst><p:set><p:cBhvr><p:cTn id="3" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>`;
    const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${effect}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
    const moving = partsRewritten(plain, (d) => d.slides.map((s) => s.part), (x) => x.replace("</p:sld>", `${timing}</p:sld>`));
    expect(await findings(plain, moving)).toEqual(['- slide 1 "Honey": the animations are gone.']);
    expect(await findings(moving, moving)).toEqual([]);
  });

  it("takes notes that lead to the next slide for written anew where slides change their order, and not notes set on the wrong slide", async () => {
    const deck = (...notes: readonly [string, string, string]): Uint8Array =>
      smallDeck("Hives", ["Honey", "Wax", "Frames"].map((title, i) => slide(title, [boxOf(title, 2 + i, `${title} from the hives by the lane`)], notes[i])));
    const old = deck("Next is fire and smoke.", "Next: your first hive.", "Ask who keeps the ladder.");
    expect(await findings(deck("Next is your first hive.", "Next: the frames.", "Ask who keeps the ladder."), old)).toEqual([]);
    expect(await findings(deck("Next: your first hive.", "Ask who keeps the ladder.", ""), old)).toEqual(['- slide 1 "Honey": the speaker notes "Next is fire and smoke." are gone.']);
  });

  it("takes notes that led into the next slide for meant to go where another slide follows now, and not where the same one does", async () => {
    const deck = (...of: readonly (readonly [title: string, notes?: string])[]): Uint8Array =>
      smallDeck("Hives", of.map(([title, notes]) => slide(title, [boxOf(title, 2, `${title} by the lane`)], notes)));
    const old = deck(["Honey", "Next is fire and smoke."], ["Fire and smoke", "Next: your first hive."], ["Your first hive"]);
    expect(await findings(deck(["Fire and smoke", "Next we move on to the honey."], ["Honey", "Next: your first hive."], ["Your first hive"]), old)).toEqual([]);
    expect(await findings(deck(["Honey", "Next: your first hive."], ["Fire and smoke"], ["Your first hive"]), old)).toContainEqual('- slide 1 "Honey": the speaker notes "Next is fire and smoke." are gone.');
  });

  it("takes words that stand in another piece of the slide now, and dots, for moved on purpose", async () => {
    const dot = (name: string, y: number): GPiece => ({ kind: "shape", name, geom: "ellipse", box: box(1, y, 0.3, 0.3) });
    const old = smallDeck("Hives", [slide("Honey", [boxOf("Ready", 3, "Ready for sale"), dot("One", 4), dot("Two", 5), dot("Three", 6)])]);
    expect(await findings(smallDeck("Hives", [slide("Honey", [boxOf("All", 3, "Nine jars, ready for sale at the gate on Sunday")])]), old)).toEqual([]);
  });

  it("asks for lower rows where a table runs past the slide with rows taller than its words", async () => {
    const deck = (n: number): Uint8Array =>
      smallDeck("Hives", [slide("Honey", [{ kind: "table", name: "Jars", box: box(1, 2, 8, 0.8 * n), rows: Array.from({ length: n }, (_, k) => [`Hive ${k + 1}`, "9 jars"]) }])]);
    expect(await findings(deck(8), deck(5))).toEqual([expect.stringMatching(/^- slide 1, table 8 × 2 .* Make its rows lower, by 0\.90 in together: the words leave [\d.]+ in of them free\.$/u)]);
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

  it("names a table that runs past the slide's edge, with the width that keeps it on, and not one that did before", async () => {
    const wide = (w: number): Uint8Array => smallDeck("Hives", [slide("Honey", [{ kind: "table", name: "Jars", box: box(0.6, 2, w, 1.2), rows: [["Hive", "Jars"], ["North", "9"], ["South", "7"]] }])]);
    expect(await findings(wide(13.1), wide(12.1))).toEqual([
      `- slide 1, table 3 × 2 "Hive Jars": it runs 0.37 in past the slide's right edge, which cuts it off. Narrow its columns to 12.23 in together, from 13.10 in.`,
    ]);
    expect(await findings(wide(13.1), wide(13.1))).toEqual([]);
  });

  it("names an arrow left with nothing at its end", async () => {
    const chart = (...pieces: GPiece[]): Uint8Array => smallDeck("Hives", [slide("From comb to jar", pieces)]);
    const old = chart(step("Cut", 1, 3), step("Spin", 5, 3), joined("Cut", "Spin", [2.6, 3.4, 2.4, 0]));
    const cut = partsRewritten(old, (d) => d.slides.map((s) => s.part), (xml) => xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*name="Spin"[\s\S]*?<\/p:sp>/u, ""));
    expect(await findings(cut, old)).toEqual([
      '- slide 1 "From comb to jar": the text box "Spin" is gone.',
      '- slide 1 "From comb to jar": an arrow ends in nothing, as the piece it joined is gone. Lead it to another piece, or take it away with the one that is gone.',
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

  it("names the agenda's line for a slide that was taken out, and not one that went with it", async () => {
    const deck = (listed: readonly string[], titles: readonly string[]): Uint8Array =>
      smallDeck("Hives", [slide("Where we stand", [HONEY]), { layout: "Title and Content", pieces: [titleOf("What this covers"), contentOf([...listed])] }, ...titles.map((t) => slide(t, [boxOf("Text", 3, `${t} by the pound`)]))]);
    const [all, less] = [["Honey", "Wax", "Frames", "Swarms"], ["Honey", "Frames", "Swarms"]];
    expect(await findings(deck(all, less), deck(all, all))).toEqual([
      '- slide 2 ("Wax"): the agenda names a slide there that is gone. Take the line out, or name the slide that says it now.',
    ]);
    expect(await findings(deck(less, less), deck(all, all))).toEqual([]);
  });

  it("names the new slide that the agenda leaves out, and not a pause between two others", async () => {
    const titles = ["Honey", "Wax", "Frames", "Swarms"];
    const deck = (...more: readonly GSlide[]): Uint8Array =>
      smallDeck("Hives", [slide("Where we stand", [HONEY]), { layout: "Title and Content", pieces: [titleOf("What this covers"), contentOf(titles)] }, ...titles.slice(0, 2).map((t) => slide(t, [boxOf("Text", 3, `${t} by the pound`)])), ...more, ...titles.slice(2).map((t) => slide(t, [boxOf("Text", 3, `${t} by the pound`)]))]);
    expect(await findings(deck(slide("Smoke", [boxOf("Text", 3, "Smoke in the morning")])), deck())).toEqual([
      '- slide 2 ("Swarms"): the agenda ends there and lists every slide but the new slide 5, "Smoke". Give it its line, or say in your reply that it stays off.',
    ]);
    expect(await findings(deck(slide("Tea, back in ten minutes", [])), deck())).toEqual([]);
  });

  it("names an agenda whose lines come in another order than the slides do now", async () => {
    const deck = (listed: readonly string[], titles: readonly string[]): Uint8Array =>
      smallDeck("Hives", [slide("Where we stand", [HONEY]), { layout: "Title and Content", pieces: [titleOf("What this covers"), contentOf([...listed])] }, ...titles.map((t) => slide(t, [boxOf("Text", 3, `${t} by the pound`)]))]);
    const [all, moved] = [["Honey", "Wax", "Frames", "Swarms"], ["Honey", "Frames", "Wax", "Swarms"]];
    expect(await findings(deck(all, moved), deck(all, all))).toEqual([
      '- slide 2 ("Wax"): the agenda has it before "Frames", which is slide 4 now and comes first. Put the agenda\'s lines in the order of the slides.',
    ]);
    expect(await findings(deck(moved, moved), deck(all, all))).toEqual([]);
    expect(await findings(deck(moved, all), deck(moved, all))).toEqual([]);
  });

  it("names a line over a chart's columns that is one more column now", async () => {
    const deck = smallDeck(
      "Kilns",
      [{ layout: "Title Only", pieces: [titleOf("What we fired"), { kind: "chart", name: "Chart 3", box: box(1, 2, 8, 4), chart: 0, alt: "Pots by ware" }] }],
      [],
      [{ title: "", categories: ["Raku", "Salt glaze"], series: [{ name: "Pots", values: [96, 60] }, { name: "Pots a kiln", values: [12, 10] }] }],
    );
    const lined = partsRewritten(deck, () => ["/ppt/charts/chart1.xml" as PartName], (xml) =>
      xml.replace(/(<c:ser>(?:(?!<c:ser>)[\s\S])*?<\/c:ser>)((?:(?!<c:ser>)[\s\S])*?<\/c:barChart>)/u, (all, ser: string, rest: string) =>
        all.includes("Pots a kiln") ? `${rest}<c:lineChart><c:grouping val="standard"/>${ser.replace(/<c:invertIfNegative[^>]*>/u, "")}${/(?:<c:axId[^>]*>)+/u.exec(rest)?.[0] ?? ""}</c:lineChart>` : all,
      ),
    );
    expect(await findings(deck, lined)).toEqual([
      '- the chart: "Pots a kiln" was drawn as a line over the others and is drawn as a column like them now. Draw it as a line, in a plot of its own on the same axes, unless columns were asked for.',
    ]);
    expect(await findings(lined, deck)).toEqual([]);
  });

  it("names a sentence that calls a chart's part the smallest once another is, and not one still so", async () => {
    const deck = (raku: number, said: string): Uint8Array =>
      smallDeck(
        "Kilns",
        [{ layout: "Title Only", pieces: [titleOf("What we fired"), boxOf("Said", 1.3, said), { kind: "chart", name: "Chart 3", box: box(1, 2.4, 8, 4), chart: 0, alt: "Pots by ware" }] }],
        [],
        [{ title: "", categories: ["Raku", "Slipware", "Salt glaze"], series: [{ name: "Pots", values: [raku, 96, 60] }] }],
      );
    const said = "Raku is still the smallest group. We fire it in June.";
    expect(await findings(deck(75, said), deck(40, said))).toEqual([
      '- slide 1 ("Raku is still the smallest group. We fire it in June."): it calls "Raku" the smallest, which is 75 in the chart now, and "Salt glaze" is 60. Write what the chart shows.',
    ]);
    for (const kept of ["Slipware is the largest group.", "Raku had the smallest rise.", "Raku was the largest group in 2019."])
      expect(await findings(deck(75, kept), deck(40, kept))).toEqual([]);
  });

  it("names a sum that does not work out in a deck no earlier one is known of", async () => {
    const said = await findings(smallDeck("Fees", [{ layout: "Title and Content", pieces: [titleOf("Fees"), contentOf(["The deposit is 20% of £4,000 = £80."])] }]), null);
    expect(said.join()).toContain("20% of £4,000 makes £800, not £80");
  });

  it("names a sum that lost its result", async () => {
    const deck = (said: string): Uint8Array => smallDeck("Fees", [{ layout: "Title and Content", pieces: [titleOf("Fees"), contentOf([said])] }]);
    expect(await findings(deck("The cost is 14 loads × £35 a month"), deck("The cost is 12 loads × £35 = £420 a month"))).toEqual([
      '- slide 1 ("The cost is 14 loads × £35 a month"): "14 loads × £35" stands there without its result, which the line gave before: "12 loads × £35 = £420". Write its result after it again, worked out from the figures there now.',
    ]);
  });

  it("names a place left empty in a deck no earlier one is known of", async () => {
    expect(await findings(smallDeck("Hives", [{ layout: "Title and Content", pieces: [titleOf("Honey"), contentOf([""])] }]), null)).toEqual([
      "- slide 1, content: an empty placeholder, which a viewer sees as a gap. Fill it, or say in your reply that it waits to be filled.",
    ]);
  });

  it("leaves the places a pattern keeps empty for others on every slide made from it, and names one that the change emptied", async () => {
    const page = (title: string, words = ""): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf([words])] });
    const pattern = smallDeck("Hives", [page("Hive and year"), slide("How to weigh", [HONEY])]);
    expect(await findings(smallDeck("Hives", [page("North hive, 2027"), page("South hive, 2027"), slide("How to weigh", [HONEY])]), pattern)).toEqual([]);
    expect(await findings(smallDeck("Hives", [page("North hive")]), smallDeck("Hives", [page("North hive", "Nine jars")]))).toContainEqual(expect.stringMatching(/^- slide 1, content: an empty placeholder/u));
  });
});
