// The cells of a new table stand as their own words ask, whatever the deck's table before it holds: words on the
// left, figures on the right. A deck whose first table opens with a column of figures gave every later table that
// column's look, words set right and all. A first column of years names its rows, and stands on the left as names do.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (title: string, rows: readonly string[]): string =>
  ['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...rows.map((r) => `  | ${r} |`)].join("\n");

/** The words of slide n's table cells that are aligned right, in order. */
const rightIn = (file: string, n: number): string[] =>
  [...slideXml(file, n).matchAll(/<a:tc>[\s\S]*?<\/a:tc>/gu)]
    .filter(([c]) => /<a:pPr[^>]* algn="r"/u.test(c))
    .map(([c]) => [...c.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join(""));

const WORDS = ["Kiln | Fired by | Fault", "Low kiln | Gas | Door sticks", "Old kiln | Wood | Needs two people"];

describe("a new table after one that opens with a column of figures", () => {
  it("has its words on the left and only its figures on the right", async () => {
    const { file } = await newDeck(
      slide("Pots by batch", ["Batch | Pots", "12 | 140", "13 | 155"]),
      slide("Three kilns", WORDS),
      slide("What they burn", ["Kiln | Bags | Note", "Low kiln | 14 | Cheap", "Old kiln | 30 | Local"]),
    );
    expect({ first: rightIn(file, 2), words: rightIn(file, 3), mixed: rightIn(file, 4) }).toEqual({
      first: ["Batch", "Pots", "12", "140", "13", "155"],
      words: [],
      mixed: ["Bags", "14", "30"],
    });
  });

  it("has a first column of years on the left, and the figures of the table after it on the right", async () => {
    const { file } = await newDeck(
      slide("Pots by year", ["Year | Pots", "2031 | 140", "2032 | 155"]),
      slide("What they burn", ["Kiln | Bags | Note", "Low kiln | 14 | Cheap", "Old kiln | 30 | Local"]),
    );
    expect({ years: rightIn(file, 2), next: rightIn(file, 3) }).toEqual({
      years: ["Pots", "140", "155"],
      next: ["Bags", "14", "30"],
    });
  });

  it("has its figures on the right after a table that holds none", async () => {
    const { file } = await newDeck(
      slide("Three kilns", WORDS),
      slide("What they burn", ["Kiln | Bags", "Low kiln | 14", "Old kiln | 30"]),
    );
    expect({ words: rightIn(file, 2), next: rightIn(file, 3) }).toEqual({ words: [], next: ["Bags", "14", "30"] });
  });

  it("has figures that share a unit on the right, their header with them, and those of several units on the left", async () => {
    const { file } = await newDeck(
      slide("What they burn", [
        "Kiln | Power | Clay | Firing | Shelf | Lit",
        "Low kiln | 80 kW | 1 crate | 3 days | 12a | 3 May",
        "Old kiln | 120 kW | 40 crates | 2 weeks | 14a | 9 May",
      ]),
    );
    expect(rightIn(file, 2)).toEqual(["Power", "Clay", "80 kW", "1 crate", "120 kW", "40 crates"]);
  });

  it("has a column of figures on the right where a total is typed in bold", async () => {
    const { file } = await newDeck(
      slide("What it costs", ["Part | Fee | Due", "Survey | £8,250 | May", "Plans | £20,000 | June", "**Total** | **£28,250** |"]),
    );
    expect(rightIn(file, 2)).toEqual(["Fee", "£8,250", "£20,000", "£28,250"]);
  });
});
