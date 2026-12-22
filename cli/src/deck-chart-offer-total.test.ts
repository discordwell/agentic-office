// A new slide whose table leaves room is offered a chart of the table's numbers: of the parts alone, without the row
// that totals them, and of three or more where one is left out.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

/** What the save says of a new slide with this table. */
const saved = async (...rows: readonly string[]): Promise<string> =>
  (await newDeck(`# slide · layout "Title and Content"\ntitle: What the ferry costs\ncontent: table · text 14 pt\n${rows.map((r) => `  | ${r} |`).join("\n")}`)).saved;

describe("the chart offered for a table that leaves room", () => {
  it("leaves out the row that totals the others, and says so", async () => {
    const text = await saved("Item | Cost", "Diesel | 420", "Crew | 610", "Berth | 180", "Total | 1,210");
    expect(text).toContain("Filled by a chart of its numbers, their total left to the title");
    expect(text).toContain("categories: Diesel · Crew · Berth\n");
    expect(text).toContain('series "Cost": 420 · 610 · 180\n');
  });

  it("leaves out a total known by its sums alone", async () => {
    const text = await saved("Item | Last year | This year", "Diesel | 420 | 510", "Crew | 610 | 640", "Berth | 180 | 175", "All of it | 1,210 | 1,325");
    expect(text).toContain("categories: Diesel · Crew · Berth\n");
  });

  it("takes every row of a table with no total", async () => {
    const text = await saved("Route | Trips", "North quay | 420", "Island | 610", "Lighthouse | 180");
    expect(text).toContain("Filled by a chart of its numbers: ");
    expect(text).toContain("categories: North quay · Island · Lighthouse\n");
  });

  it("is not offered for two parts and their total", async () => {
    const text = await saved("Item | Cost", "Diesel | 420", "Crew | 610", "Total | 1,030");
    expect(text).not.toContain("a chart of its numbers");
  });
});
