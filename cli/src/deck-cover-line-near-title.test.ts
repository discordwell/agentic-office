// The line under the title of a new deck's title slide and section slide stands near the title, of one line or of three,
// and a title of three lines keeps clear of the line over it.
import { fitSlide, packMetrics } from "@agentic-office/service/core/fit";
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const LINES = {
  "Title Slide": (title: string) => `# slide · layout "Title Slide"\nkicker: The guild\ntitle: ${title}\nsubtitle: For the weavers' meeting`,
  "Section Header": (title: string) => `# slide · layout "Section Header"\ntitle: ${title}\ntext: The first three months`,
};

/** The inches between the words of the title of slide 2 and those of the line under it, or of the one over it. */
function between(file: string, line: "under" | "over"): number {
  const { model, slide } = slideOf(file, 2);
  const inks = fitSlide(model, slide, packMetrics()).pieces.map((e) => e.ink);
  const [title, other] = [0, line === "under" ? 1 : 2].map((idx) => inks[slide.pieces.findIndex((p) => p.placeholder?.idx === idx)]);
  if (title == null || other == null) throw new Error("the title and the line have words");
  const [above, below] = line === "under" ? [title, other] : [other, title];
  return (below.y - above.y - above.h) / 914_400;
}

const LONG = "The dye house moves to the lower barn before the winter orders are due";

describe.each(Object.entries(LINES))("%s", (_, slide) => {
  it("has its second line near a short title", async () => {
    const { file } = await newDeck(slide("Two new looms"));
    expect(between(file, "under")).toBeGreaterThan(0.3);
    expect(between(file, "under")).toBeLessThan(0.8);
  });

  it("has its second line under a title of three lines", async () => {
    const { file, saved } = await newDeck(slide(LONG));
    expect(between(file, "under")).toBeGreaterThan(0.3);
    expect(between(file, "under")).toBeLessThan(0.8);
    expect(saved).not.toContain("⚑");
  });
});

it("keeps a title of three lines clear of the line over it", async () => {
  const { file } = await newDeck(LINES["Title Slide"](LONG));
  expect(between(file, "over")).toBeGreaterThan(0.2);
});
