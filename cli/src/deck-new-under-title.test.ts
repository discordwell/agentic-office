// What a new deck's slide holds under its title: a table, cards or a chart starts lower under a title of two lines
// than under one of one, clear of its words.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, underTitle } from "./testing/new-deck.ts";

afterEach(removeCopies);

const LONG = "The kiln at the lower yard fires twice as many pots a week as the old one did in a month of summer";
const TABLE = `content:
  | Kiln | Pots | Fuel |
  | Lower yard | 240 | Gas |
  | Old barn | 60 | Wood |`;
const CARDS = `content: pieces · row
  - icon: clock
    heading: Two days
    text: From raw to glazed
  - icon: users
    heading: Four hands
    text: One firing, one watch`;
const CHART = `content: chart column
  categories: May · June
  series "Pots": 210 · 240
  alt: Pots rose from 210 in May to 240 in June`;
const slide = (title: string, content: string, layout = "Title and Content"): string =>
  `# slide · layout "${layout}"\ntitle: ${title}\n${content}`;

describe("a title's lines and what stands under them", () => {
  it.each([
    ["a table", TABLE],
    ["cards", CARDS],
    ["a chart", CHART],
  ])("%s stands a quarter inch or more under two lines, and where the layout has it under one", async (_, content) => {
    const { file, saved } = await newDeck(slide(LONG, content), slide("Pots a week", content));
    expect(saved).not.toMatch(/^- .*(its place|chart .*⚑)/mu);
    expect(underTitle(file, 2)).toBeGreaterThanOrEqual(0.245);
    expect(underTitle(file, 3)).toBeGreaterThanOrEqual(0.245);
  });
});
