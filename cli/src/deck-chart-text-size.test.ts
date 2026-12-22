// A chart as wide as the slide of a new deck has labels and axis words of 14 pt or more, which a room can read.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, partOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const CHART = `content: chart column
  categories: May · June
  series "Pots": 210 · 240
  alt: Pots rose from 210 in May to 240 in June`;
const slide = (title: string, content: string, layout = "Title and Content"): string =>
  `# slide · layout "${layout}"\ntitle: ${title}\n${content}`;

it("a chart across the slide has labels of 14 pt or more", async () => {
  const { file } = await newDeck(slide("Pots a week", CHART), `${slide("Pots", CHART, "Content and Takeaway")}\ntakeaway: June was the best month`);
  for (const n of [1, 2]) {
    const sizes = [...partOf(file, `/ppt/charts/chart${n}.xml`).matchAll(/ sz="(\d+)"/gu)].map((m) => Number(m[1]));
    expect(Math.min(...sizes)).toBeGreaterThanOrEqual(1400);
  }
});
