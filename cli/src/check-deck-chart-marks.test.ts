// ao check on what was set by hand on one point of a deck's chart, a colour that picks a bar out or a typed label, and
// stayed on the point's number while the chart's figures were written anew.
import { afterEach, expect, it } from "vitest";
import { box, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const BOATS = ["Wren", "Tern", "Skua", "Dunlin", "Plover"];
interface Drawn {
  readonly boats?: readonly string[];
  readonly loads?: readonly number[];
  /** The points, from 0, drawn in a colour of their own. */
  readonly red?: readonly number[];
  /** What is typed on points. */
  readonly labels?: Readonly<Record<number, string>>;
}

/** A slide with a chart of what each boat carried. */
function deck({ boats = BOATS, loads = [31, 28, 52, 19, 24], red = [], labels = {} }: Drawn): Uint8Array {
  const slide: GSlide = { layout: "Title Only", pieces: [titleOf("What the boats carried"), { kind: "chart", name: "Loads", box: box(1, 2, 7, 4), chart: 0, alt: "Loads by boat" }] };
  const made = smallDeck("Boats", [slide], [], [{ title: "", categories: [...boats], series: [{ name: "Loads", values: [...loads] }] }]);
  const points = red.map((i) => `<c:dPt><c:idx val="${i}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="C0392B"/></a:solidFill></c:spPr></c:dPt>`).join("");
  const shows = (on: 0 | 1): string => `<c:showLegendKey val="0"/><c:showVal val="${on}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>`;
  const typed = Object.entries(labels).map(([i, text]) => `<c:dLbl><c:idx val="${i}"/><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr lang="en-GB"/><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx>${shows(1)}</c:dLbl>`).join("");
  return editedPart(made, "ppt/charts/chart1.xml", (xml) =>
    xml.replace(/<c:dLbls>.*?<\/c:dLbls>/gsu, "").replace("<c:cat>", `${points}${typed === "" ? "" : `<c:dLbls>${typed}${shows(0)}</c:dLbls>`}<c:cat>`),
  );
}

async function said(now: Drawn, old: Drawn): Promise<string[]> {
  const { text } = await runAo(["check", written("Boats.pptx", deck(now)), "--against", written("Boats, as it was.pptx", deck(old))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
/** The boats in the order of what they carried. */
const SORTED: Drawn = { boats: ["Skua", "Wren", "Tern", "Plover", "Dunlin"], loads: [52, 31, 28, 24, 19] };

it("names a colour that picked one bar out and is on another since the order changed", async () => {
  expect(await said({ ...SORTED, red: [3] }, { red: [3] })).toEqual([
    '- slide 1 "What the boats carried", the chart: the colour that picked out "Dunlin" is on "Plover" now, as it stayed on the 4th point while the order changed. Give it to "Dunlin" (python-pptx: series.points[4].format) and take it off "Plover" (the c:dPt whose c:idx is 3).',
  ]);
  expect(await said({ ...SORTED, red: [4] }, { red: [3] })).toEqual([]);
});

it("names a colour left on the next bar where the one it picked out went", async () => {
  expect(await said({ boats: ["Wren", "Tern", "Dunlin", "Plover"], loads: [31, 28, 19, 24], red: [2] }, { loads: [31, 28, 27, 19, 24], red: [2] })).toEqual([
    '- slide 1 "What the boats carried", the chart: the colour that picked out "Skua" is on "Dunlin" now, as it stayed on the 3rd point while "Skua" went. Take it off (the c:dPt whose c:idx is 2), or give it to the point that it is meant for.',
  ]);
});

it("says nothing where the colour marks the highest, the lowest or the last point still, or each point has its own", async () => {
  expect(await said({ boats: ["Skua", "Wren", "Tern", "Plover", "Dunlin"], loads: [30, 31, 55, 24, 19], red: [2] }, { red: [2] })).toEqual([]);
  const months = { boats: ["May", "June", "July", "August"], loads: [12, 14, 13, 13], red: [3] };
  expect(await said({ boats: ["June", "July", "August", "September"], loads: [14, 13, 13, 12.5], red: [3] }, months)).toEqual([]);
  expect(await said({ ...SORTED, red: [0, 1, 2, 3, 4] }, { red: [0, 1, 2, 3, 4] })).toEqual([]);
  expect(await said({ boats: ["Wren", "Tern", "Ferry Skua", "Dunlin", "Plover"], red: [2] }, { red: [2] })).toEqual([]);
});

it("names a label typed on a bar that gives its figure of before, or stands on another bar", async () => {
  expect(await said({ loads: [31, 28, 57, 19, 24], labels: { 2: "52, a record" } }, { labels: { 2: "52, a record" } })).toEqual([
    '- slide 1 "What the boats carried", the chart: the label "52, a record" typed on "Skua" still gives the figure of before, where the chart draws 57 there now. Type what it draws now (python-pptx: series.points[2].data_label), and see whether the rest of the label still holds.',
  ]);
  expect(await said({ ...SORTED, labels: { 2: "52, a record" } }, { labels: { 2: "52, a record" } })).toEqual([
    '- slide 1 "What the boats carried", the chart: the label "52, a record" that was typed on "Skua" stands on "Tern" now, which draws 28. Put it on "Skua" (python-pptx: series.points[0].data_label), with the figure drawn there, and take it off "Tern" (the c:dLbl whose c:idx is 2).',
  ]);
  expect(await said({ ...SORTED, labels: { 0: "52, a record" } }, { labels: { 2: "52, a record" } })).toEqual([]);
  expect(await said({ loads: [31, 28, 57, 19, 24], labels: { 2: "57, a record" } }, { labels: { 2: "52, a record" } })).toEqual([]);
});
