// The line under the title of a new deck's title slide and section slide stands near a title of one line, and still
// clear of one of three.
import { fitSlide, packMetrics } from "@agentic-office/service/core/fit";
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const LINES = {
  "Title Slide": (title: string) => `# slide · layout "Title Slide"\nkicker: The guild\ntitle: ${title}\nsubtitle: For the weavers' meeting`,
  "Section Header": (title: string) => `# slide · layout "Section Header"\ntitle: ${title}\ntext: The first three months`,
};

/** The inches between the title's words on slide 2 and the words of the line under it, its first body text. */
function under(file: string): number {
  const { model, slide } = slideOf(file, 2);
  const inks = fitSlide(model, slide, packMetrics()).pieces.map((e) => e.ink);
  const [title, line] = [0, 1].map((idx) => inks[slide.pieces.findIndex((p) => p.placeholder?.idx === idx)]);
  if (title == null || line == null) throw new Error("the title and the line under it have words");
  return (line.y - title.y - title.h) / 914_400;
}

describe.each(Object.entries(LINES))("%s", (_, slide) => {
  it("has its second line near a short title", async () => {
    const { file } = await newDeck(slide("Two new looms"));
    expect(under(file)).toBeLessThan(1.6);
  });

  it("has its second line under a title of three lines", async () => {
    const { file, saved } = await newDeck(slide("The dye house moves to the lower barn before the winter orders are due"));
    expect(under(file)).toBeGreaterThan(0.1);
    expect(saved).not.toContain("⚑");
  });
});
