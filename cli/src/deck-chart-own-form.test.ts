// A chart of a new deck has the form its own numbers ask for, whatever the deck's other charts are: a few bars are
// labelled with their values, with no value axis and no legend, beside a chart of many bars that has both.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, partOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const values = (from: number): string => MONTHS.map((_, i) => from + i * 10).join(" · ");
const MANY = `# slide · layout "Title and Content"\ntitle: Two kilns by month\ncontent: chart column\n  categories: ${MONTHS.join(" · ")}\n  series "East": ${values(200)}\n  series "West": ${values(150)}\n  alt: Two kilns`;
const few = (title: string): string =>
  `# slide · layout "Title and Content"\ntitle: ${title}\ncontent: chart bar\n  categories: Mugs · Dishes · Jugs\n  series "Sold": 420 · 310 · 90\n  alt: Pots sold`;

const shape = (xml: string): { axis: boolean; legend: boolean; labels: boolean } => ({
  axis: /<c:valAx>.*?<c:delete val="0"\/>/su.test(xml),
  legend: xml.includes("<c:legend>"),
  labels: xml.includes('<c:showVal val="1"/>'),
});

it("a chart of few bars keeps its labels beside one of many bars, in the same save and in a later one", async () => {
  const { file } = await newDeck(MANY, few("What sold"));
  expect(shape(partOf(file, "/ppt/charts/chart1.xml"))).toEqual({ axis: true, legend: true, labels: false });
  expect(shape(partOf(file, "/ppt/charts/chart2.xml"))).toEqual({ axis: false, legend: false, labels: true });
  writeFileSync(join(`${file}.ao`, "slides", "03a.md"), `${few("What sold in the spring")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(shape(partOf(file, "/ppt/charts/chart3.xml"))).toEqual({ axis: false, legend: false, labels: true });
});
