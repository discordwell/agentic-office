// ao check on a chart put into a deck: named where its series are drawn in fixed colours that stand nowhere in that deck.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const mark: GPiece = { kind: "shape", name: "Mark", geom: "rect", box: box(1, 6.6, 1, 0.3), fill: { rgb: "1F7A5C" }, body: { paras: [{ runs: [{ text: "Oar loft", size: 12 }] }] } };
/** A slide on two years' hires, with a chart of them whose series have these fills; null: with none. */
function deck(fills: readonly string[] | null): Uint8Array {
  const slide = (...more: GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf("What the boats earned"), mark, ...more] });
  if (fills === null) return smallDeck("Boats", [slide()]);
  const chart = { title: "", categories: ["Skiff", "Gig", "Punt"], series: fills.map((_, k) => ({ name: `203${k}`, values: [31 + k, 28, 52] })) };
  const made = smallDeck("Boats", [slide({ kind: "chart", name: "Hires", box: box(1, 2, 7, 4), chart: 0, alt: "Hires by boat" })], [], [chart]);
  let k = 0;
  return editedPart(made, "ppt/charts/chart1.xml", (xml) => xml.replace(/(<c:ser>.*?<\/c:tx>)(?:<c:spPr>.*?<\/c:spPr>)?/gsu, (_, head: string) => `${head}<c:spPr><a:solidFill>${fills[k++] ?? ""}</a:solidFill></c:spPr>`));
}
async function said(now: Uint8Array, old: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Boats.pptx", now), "--against", written("Boats, as it was.pptx", old)], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("nowhere else in the deck"));
}
const fixed = (hex: string): string => `<a:srgbClr val="${hex}"/>`;

it("names a new chart in colours that the deck has nowhere", async () => {
  expect(await said(deck([fixed("F47230"), fixed("257DE0")]), deck(null))).toEqual([
    '- slide 1 "What the boats earned", the chart: its series are drawn in F47230 and 257DE0, which stand nowhere else in the deck. Give them the deck\'s own (python-pptx: `series.format.fill.solid()`, `series.format.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1`, and so on).',
  ]);
});

it("says nothing where one of them is the deck's own, a theme's colour or a grey, or where the chart was there before", async () => {
  expect(await said(deck([fixed("1F7A5C"), fixed("257DE0")]), deck(null))).toEqual([]);
  expect(await said(deck(['<a:schemeClr val="accent1"/>', fixed("257DE0")]), deck(null))).toEqual([]);
  expect(await said(deck([fixed("595959"), fixed("A0A0A0")]), deck(null))).toEqual([]);
  expect(await said(deck([fixed("F47230"), fixed("257DE0")]), deck([fixed("1F7A5C"), fixed("1F7A5C")]))).toEqual([]);
});

it("says nothing of a chart in red, amber and green, and names one in a palette that has them beside a blue", async () => {
  expect(await said(deck([fixed("2E8B3D"), fixed("E09A10"), fixed("C01F1F")]), deck(null))).toEqual([]);
  expect(await said(deck([fixed("1F77B4"), fixed("FF7F0E"), fixed("2CA02C"), fixed("D62728")]), deck(null))).toHaveLength(1);
});
