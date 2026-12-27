// ao check on typed references to what begins with a label and a typed number, "Appendix B: Costs", "Figure 2: The boats
// in May", "Step 3: Paint", once another one was put in before it or it was taken out.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const file = (lines: readonly string[]): string => wordFile("Quay.docx", lines.map((l) => (l.startsWith("# ") ? para(l.slice(2), "Heading1") : para(l))).join(""));
async function said(now: readonly string[], old: readonly string[]): Promise<string[]> {
  const { text } = await runAo(["check", file(now), "--against", file(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const PARTS = ["# Appendix A: Costs", "The piles cost £9,000.", "# Appendix B: Drawings", "The drawings hang in the oar loft."];
const MORE = ["# Appendix A: Permits", "The permit runs until May.", "# Appendix B: Costs", "The piles cost £9,000.", "# Appendix C: Drawings", "The drawings hang in the oar loft."];

it("names a letter that stands for another appendix now", async () => {
  const text = "Who pays is in Appendix A and the plan of the quay in Appendix B.";
  expect(await said([text, ...MORE], [text, ...PARTS])).toEqual([
    `- the text ("${text}"): the numbers they name stand for other items now. Write "Appendix B" and "Appendix C" there, in that order.`,
  ]);
  const both = "Appendices A and B are part of this offer.";
  expect(await said([both, ...MORE], [both, ...PARTS])).toEqual([expect.stringContaining('Write "Appendices B and C" there.')]);
  expect(await said([text, ...PARTS.slice(0, 2)], [text, ...PARTS])).toEqual([expect.stringContaining('"Appendix B" names "Drawings", which this work took out')]);
});

it("names a typed caption's old number, in a short form too, and a step's", async () => {
  const pictures = ["Figure 1: The quay from the east", "Figure 2: The boats in May"];
  const now = ["Figure 1: The oar loft", "Figure 2: The quay from the east", "Figure 3: The boats in May"];
  expect(await said([...now, "Eleven boats lie there (Fig. 2)."], [...pictures, "Eleven boats lie there (Fig. 2)."])).toEqual([
    '- the text ("Eleven boats lie there (Fig. 2)."): "Fig. 2" names "The boats in May", which has another number now. Write "Fig. 3" there.',
  ]);
  const steps = ["Step 1: Wash the hull", "Step 2: Dry it", "Step 3: Paint it", "Wait two days before step 3."];
  expect(await said(["Step 1: Wash the hull", "Step 2: Rub it down", "Step 3: Dry it", "Step 4: Paint it", "Wait two days before step 3."], steps)).toEqual([expect.stringContaining('Write "step 4" there.')]);
});

it("says nothing where the text went along, or names another paper's appendix", async () => {
  expect(await said(["Who pays is in Appendix B.", ...MORE], ["Who pays is in Appendix A.", ...PARTS])).toEqual([]);
  const other = "The rent is in Appendix B of the lease.";
  expect(await said([other, ...MORE], [other, ...PARTS])).toEqual([]);
});

it("says nothing of an option whose slide or heading went where the file still says what it is", async () => {
  const slip = ["# What we weighed", "We ask you to take Option B: lengthen the slip.", "Option A costs less in the first year."];
  const both = ["# Option A: Mend the jetty", "Two weeks of work.", "# Option B: Lengthen the slip", "Six weeks of work."];
  const table = ["Option A: mend", "The jetty is mended each spring."];
  expect(await said([...slip, ...table], [...slip, ...table, ...both])).toEqual([]);
  expect(await said(slip, [...slip, ...both])).toEqual([
    '- the text ("Option A costs less in the first year."): "Option A" names "Mend the jetty", which this work took out. Name what holds now, or take the words out.',
  ]);
});
