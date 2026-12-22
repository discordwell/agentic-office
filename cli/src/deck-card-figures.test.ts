// Cards that hold a figure: beside one, a card with no figure keeps its heading and text together.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, partOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (title: string, content: string, layout = "Title and Content"): string =>
  `# slide · layout "${layout}"\ntitle: ${title}\n${content}`;

it("a card's heading and text stay together beside a card with a figure", async () => {
  const cards = `content: pieces · row
  - icon: clock
    stat: 71%
    text: of pots glazed in the week they are thrown
    chip: Aim 60%
  - icon: users
    heading: Two hundred pots a week
    text: Thrown by four, glazed by two, fired on Fridays`;
  const { file } = await newDeck(slide("Most pots are glazed in a week", cards));
  const xml = partOf(file, "/ppt/slides/slide2.xml");
  const card = /<a:p>(?:(?!<\/a:p>).)*Two hundred pots a week.*?<\/a:p>/su.exec(xml)?.[0] ?? "";
  const after = Number(/<a:spcAft><a:spcPts val="(\d+)"/u.exec(card)?.[1] ?? 0);
  expect(card).not.toBe("");
  expect(after).toBeLessThanOrEqual(600);
});
