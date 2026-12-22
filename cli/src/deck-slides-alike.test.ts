// Two slides in a row of one form look like one slide shown twice: a save that adds them to a deck made from nothing
// names the pair, with the form one of the two could take and the lines that write it, whole. A pair whose words name
// no other form, and slides of different forms, are not named.
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { done, toldLines } from "./testing/told-lines.ts";

afterEach(removeCopies);

const HEAD = /^Slides in a row that look alike\b/u;
const figure = (title: string, n: string, means: string): string =>
  ['# slide · layout "Big Number"', `title: ${title}`, "content:", `  ${n}`, `takeaway: ${means}`].join("\n");
const table = (title: string, ...rows: string[]): string =>
  ['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...rows.map((r) => `  | ${r} |`)].join("\n");

const CRACKED = figure("One pot in three cracks", "34%", "Counted over the summer. We aim for one in ten.");
const RAKU = figure("One buyer takes most of them", "41%", "Raku House's share of our pots. In May it sent back a whole crate for one crack in the glaze, and asked how we check the pots.");
const KILNS = table(
  "Four kilns and what ails them",
  "Kiln | Fuel | What ails it",
  "East | Gas | The door sticks in wet weather and lets out heat",
  "West | Wood | It needs two people through the night, and a third to cut",
  "North | Gas | The burner is older than its maker's spare parts",
  "Yard | Wood | It stands in the rain, and the bricks have moved",
);
const PLAN = table(
  "The plan",
  "Date | Step",
  "4 March | Clay dug at the lower field and left under sacking to dry",
  "2 May | Kiln lit, with both crews there through the first night",
  "9 June | First pots out, counted and marked by the crew that fired them",
  "1 July | Raku House comes to see how the second firing went",
  "9 August | First sale",
);

describe("two slides in a row of one form", () => {
  it("are named with the lines of the form one of them could take, and once written so are not", async () => {
    const { file, saved } = await newDeck(CRACKED, RAKU, KILNS, PLAN);
    const [raku, plan] = [3, 5].map((n) => toldLines(file, saved, HEAD, n));
    expect({ layout: raku?.layout, raku: raku?.lines, plan: plan?.lines.slice(0, 3) }).toEqual({
      layout: "Title and Content",
      raku: [
        "pieces · row",
        "  - stat: 41%",
        "    text: Raku House's share of our pots",
        "    tone: dark",
        "pieces · column · beside",
        "  - text: In May it sent back a whole crate for one crack in the glaze, and asked how we check the pots",
      ],
      plan: ["pieces · timeline", "  - heading: 4 March", "    text: Clay dug at the lower field and left under sacking to dry"],
    });
    if (raku != null) done(file, 3, raku);
    if (plan != null) done(file, 5, plan);
    const again = await ao("save", file);
    expect([again.exit, HEAD.test(again.text), again.text.split("\n").filter((l) => /^- .*⚑/u.test(l))]).toEqual([0, false, []]);
  });

  it("are not named where their forms differ, or their words name no other", async () => {
    const wide = (title: string): string =>
      table(
        title,
        "Kiln | Fuel | Crew | Heat | Bricks | What ails it",
        ...["East", "West", "North", "Yard", "Low", "Old"].map((k) => `${k} | Gas | Two | High | Red | The door sticks`),
      );
    const { saved } = await newDeck(CRACKED, wide("Six kilns"), RAKU, wide("Six more"), wide("And six"));
    expect(saved.split("\n").filter((l) => HEAD.test(l))).toEqual([]);
  });
});
