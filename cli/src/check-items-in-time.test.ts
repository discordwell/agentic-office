// ao check names an item of a list that went by its items' days, and whose own day no longer fits its place.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { item, otherTool, para } from "./testing/lists.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const STEPS = ["Vote on the slip on 4 May", "Order the timber by 20 May", "Open the slip on 1 September"];
const deck = (lines: readonly string[]): string => written("Slip.pptx", smallDeck("Slip", [{ layout: "Title and Content", pieces: [titleOf("Next steps"), contentOf(lines)] }]));
const BULLETS = '<w:abstractNum w:abstractNumId="7"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum>';
const text = (lines: readonly string[]): string => otherTool("Slip.docx", para("What comes next for the slip.") + lines.map((l) => item(l, 7)).join(""), BULLETS, '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>');

const MEND = "Put it at its place by its day, or, if the day is not the one meant, put that right; if both are meant so, name it in your reply.";
const ordered = async (now: string, old: string): Promise<string[]> => {
  const { text: said } = await runAo(["check", now, "--against", old], { PATH: "" });
  return said.split("\n").filter((l) => l.includes("the order of their days")).map((l) => l.replace(/^.*?: the items/u, "the items"));
};
const later = STEPS.with(1, "Order the timber by 20 September");

describe.each([["a slide's list", deck], ["a Word file's list", text]])("the days of %s", (_, made) => {
  it("names the item whose new day is past the next one's", async () => {
    expect(await ordered(made(later), made(STEPS))).toEqual([`the items stood in the order of their days, and "20 September" stands before "1 September". ${MEND}`]);
  });

  it("names a new item put under a later one", async () => {
    expect(await ordered(made([...STEPS, "Paint the gate by 2 June"]), made(STEPS))).toEqual([`the items stood in the order of their days, and "2 June" stands after "1 September". ${MEND}`]);
  });

  it("says nothing of a day that fits, of a list that had no order, and of an item with no day", async () => {
    expect(await ordered(made(STEPS.with(1, "Order the timber by 20 June")), made(STEPS))).toEqual([]);
    expect(await ordered(made([...STEPS, "Thank those who helped"]), made(STEPS))).toEqual([]);
    expect(await ordered(made([...later, "Paint the gate by 2 June"]), made(later))).toEqual([]);
    expect(await ordered(made(["Vote on the slip on 4 May", "Order the timber by 20 September"]), made(["Vote on the slip on 4 May", "Order the timber by 20 May"]))).toEqual([]);
  });
});
