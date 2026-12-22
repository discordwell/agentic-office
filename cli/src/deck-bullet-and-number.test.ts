// New lines typed with a bullet and a number, `• 1. words`, on an agenda or a closing slide are the numbered list they
// count: the deck draws the numbers, and neither a bullet nor the typed number stands beside them. One such line alone
// is a bullet's words.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const drawn = (file: string): { readonly numbers: number; readonly words: string[] } => {
  const xml = slideXml(file, 2);
  return {
    numbers: [...xml.matchAll(/<a:buAutoNum type="arabicPeriod"/gu)].length,
    words: [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "").filter((w) => /clay|kiln|sale/u.test(w)),
  };
};

it.each(["Agenda", "Closing"])("a list so typed on the %s layout is numbered once", async (layout) => {
  const { file } = await newDeck(`# slide · layout "${layout}"\ntitle: Today\ncontent:\n  • 1. The clay\n  • 2. The kiln\n  • 3. The sale`);
  expect(drawn(file)).toEqual({ numbers: 3, words: ["The clay", "The kiln", "The sale"] });
});

it("one line so typed is a bullet's words", async () => {
  const { file } = await newDeck('# slide · layout "Agenda"\ntitle: Today\ncontent:\n  • 1. The clay first\n  • Then the kiln');
  expect(drawn(file)).toEqual({ numbers: 0, words: ["1. The clay first", "Then the kiln"] });
});
