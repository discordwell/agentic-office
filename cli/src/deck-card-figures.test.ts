// Cards that hold a figure: beside one, a card with no figure keeps its heading and text together; one figure in a card
// as wide as the slide stands large beside its words, and cards side by side have theirs over their words.
import { afterEach, describe, expect, it } from "vitest";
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

describe("one figure in a card as wide as the slide", () => {
  const band = (text: string): string => `content: pieces · row
  - stat: 12
    text: ${text}
    chip: Aim 10`;
  const placeOf = (xml: string, words: string): { x: number; size: number } => {
    const sp = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes(`>${words}`)) ?? "";
    const [, x] = /<a:off x="(\d+)"/u.exec(sp) ?? [];
    return { x: Number(x) / 914_400, size: Number(/ sz="(\d+)"/u.exec(sp)?.[1] ?? 0) / 100 };
  };

  it("stands large at the left, and its words beside it", async () => {
    const { file } = await newDeck(slide("Fewer cracked pots", band("cracked pots a week, where there were thirty")));
    const xml = partOf(file, "/ppt/slides/slide2.xml");
    const figure = placeOf(xml, "12");
    expect(figure.size).toBeGreaterThanOrEqual(60);
    expect(figure.x).toBeLessThan(1.2);
    const own = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes(">12<")) ?? "";
    expect(own).not.toContain("cracked pots a week");
  });

  it("two cards side by side keep their figures over their words", async () => {
    const { file } = await newDeck(slide("Fewer cracked pots", `${band("cracked pots a week")}\n  - stat: 9\n    text: hours a week at the kiln`));
    const xml = partOf(file, "/ppt/slides/slide2.xml");
    const card = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes(">12<")) ?? "";
    expect(card).toContain("cracked pots a week");
  });
});
