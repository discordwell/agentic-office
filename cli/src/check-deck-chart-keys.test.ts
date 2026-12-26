// ao check on a deck's chart of several series that no legend and no words on the slide tell apart.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

interface Drawn {
  readonly names?: readonly string[];
  readonly title?: string;
  readonly beside?: string;
  readonly legend?: boolean;
}
/** A slide with a chart of what the boats carried, one series for each name. */
function deck({ names = ["Upper wharf", "Lower wharf"], title = "What the boats carried", beside = "", legend = false }: Drawn): Uint8Array {
  const words: GPiece[] = beside === "" ? [] : [{ kind: "shape", name: "Beside", textBox: true, box: box(9, 2, 3, 0.6), body: { paras: [{ runs: [{ text: beside, size: 14 }] }] } }];
  const slide: GSlide = { layout: "Title Only", pieces: [titleOf(title), { kind: "chart", name: "Loads", box: box(1, 2, 7, 4), chart: 0, alt: "Loads by boat" }, ...words] };
  const made = smallDeck("Boats", [slide], [], [{ title: "", categories: ["Wren", "Tern", "Skua"], series: names.map((name, k) => ({ name, values: [31 + k, 28 - k, 52 + k] })) }]);
  const key = '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>';
  return editedPart(made, "ppt/charts/chart1.xml", (xml) => xml.replace(/<c:legend>.*?<\/c:legend>/gsu, "").replace("</c:plotArea>", `</c:plotArea>${legend ? key : ""}`));
}
async function said(now: Drawn, was: Drawn): Promise<string[]> {
  const { text } = await runAo(["check", written("Boats.pptx", deck(now)), "--against", written("Boats, as it was.pptx", deck(was))], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("which is which"));
}

it("names one that got a second series and has no legend", async () => {
  expect(await said({}, { names: ["Upper wharf"] })).toEqual([
    '- slide 1: the chart draws "Upper wharf" and "Lower wharf" and nothing on the slide says which is which. Give it a legend (python-pptx: `chart.has_legend = True`, then `chart.legend.include_in_layout = False`), or the names beside what they draw.',
  ]);
});

it("says nothing where a legend or words on the slide tell them apart, or where it stood so before", async () => {
  const one = { names: ["Upper wharf"] };
  expect(await said({ legend: true }, one)).toEqual([]);
  expect(await said({ beside: "Dark: Upper wharf. Light: Lower wharf" }, one)).toEqual([]);
  expect(await said({ title: "Upper wharf took more than Lower wharf" }, one)).toEqual([]);
  expect(await said({}, {})).toEqual([]);
});
