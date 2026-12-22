// A sentence typed where a layout places one figure in large type overflows over the title: its ⚑ line gives the two
// lines to write, the figure alone there and the sentence on the takeaway's line, and written so the slide has no ⚑.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (content: string, takeaway: string | null): string =>
  [
    '# slide · layout "Big Number"',
    "title: Most kites never come back",
    `content: ${content}`,
    ...(takeaway === null ? [] : [`takeaway: ${takeaway}`]),
  ].join("\n");

const overOf = (file: string): string =>
  (readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .find((l) => l.includes("⚑ overflows")) ?? "").replace(/\{[a-z0-9]+\}/gu, "{a}").replace(/\d+\.\d\d in/gu, "N in").trim();

describe("a sentence in the place of one figure", () => {
  it.each([
    [
      "that opens with it",
      "6.8% of the kites we lent in the spring were lost over the lake or kept. We allow for 2%.",
      "We lent about 2,300 kites.",
      "⚑ overflows by N in (needs N in): one figure stands alone here, its sentence on the takeaway's line: write `{a} 6.8%`, and write `{a} of the kites we lent in the spring were lost over the lake or kept. We allow for 2%.`, what that line says now in the notes or on a slide of its own",
    ],
    [
      "that holds it, with no takeaway yet",
      "In May 2031 the club lost £1,400 on kites that nobody brought back to the hut",
      null,
      "⚑ overflows by N in (needs N in): one figure stands alone here, its sentence on the takeaway's line: write `{a} £1,400`, and end the `{a} takeaway ·` line with `: In May 2031 the club lost £1,400 on kites that nobody brought back to the hut`",
    ],
    [
      "that has none",
      "Most of the kites we lend out over the summer never come back to the hut",
      "It was better last year.",
      "⚑ overflows by N in (needs N in): this place is for one figure: write it alone here, and the sentence on the takeaway's line",
    ],
  ])("%s gets the lines to write in place of a text size", async (_, content, takeaway, said) => {
    const { file } = await newDeck(slide(content, takeaway));
    expect(overOf(file)).toBe(said);
  });

  it.each([["over words there"], [null]])("written as the line says, its takeaway %s, leaves no ⚑ on the slide", async (takeaway) => {
    const { file } = await newDeck(slide("6.8% of the kites we lent in the spring were lost over the lake.", takeaway));
    const text = readFileSync(slidePath(file, 2), "utf8");
    const line = text.split("\n").find((l) => l.includes("⚑ overflows")) ?? "";
    let now = text.split("\n").filter((l) => !l.includes("⚑"));
    for (const [, whole = ""] of line.matchAll(/write `(\{[^`]*)`/gu)) {
      const anchor = whole.slice(0, whole.indexOf(" "));
      now = now.map((l) => (l.trim().startsWith(anchor) ? `  ${whole}` : l));
    }
    for (const [, start = "", end = ""] of line.matchAll(/end the `([^`]*)` line with `([^`]*)`/gu))
      now = now.map((l) => (l.startsWith(start) ? `${l.replace(/:\s*$/u, "")}${end}` : l));
    writeFileSync(slidePath(file, 2), now.join("\n"));
    await ao("save", file);
    const after = readFileSync(slidePath(file, 2), "utf8");
    expect({
      flags: after.split("\n").filter((l) => l.includes("⚑")),
      figure: / 6\.8%$/mu.test(after),
      under: / of the kites we lent in the spring were lost over the lake\.$/mu.test(after),
    }).toEqual({ flags: [], figure: true, under: true });
  });
});
