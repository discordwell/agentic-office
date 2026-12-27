// ao check on a measure and the same in another unit beside it, which it is not: "36 minutes = 0.36 h".
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const file = (line: string): string => wordFile("Pump.docx", `${para("Running the pump", "Heading1")}${para(line)}`);
async function said(now: string, was?: string): Promise<string[]> {
  const { text } = await runAo(["check", file(now), ...(was === undefined ? [] : ["--against", file(was)])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const FIX = "Put it right, with what is worked out from it, or name it in your reply.";

it.each([
  ["The pump runs 36 minutes = 0.36 h a day.", `it says "36 minutes = 0.36 h", and 36 minutes is 0.6 h. ${FIX}`],
  ["The hose is 1,200 mm (12 m) long.", `it says "1,200 mm (12 m)", and 1,200 mm is 1.2 m. ${FIX}`],
  ["It is 12 miles (7.5 km) by road.", `it says "12 miles (7.5 km)", and 12 miles is 19.3 km. ${FIX}`],
])("names one in a new file: %s", async (line, seen) => {
  expect(await said(line)).toEqual([expect.stringContaining(seen)]);
});

it("names one on a slide of a deck with no older one beside it", async () => {
  const deck = smallDeck("Pump", [{ layout: "Title Only", pieces: [titleOf("Running the pump"), boxOf("Step", 3, "It runs 36 minutes = 0.36 h a day")] }]);
  const { text } = await runAo(["check", written("Pump.pptx", deck)], { PATH: "" });
  expect(text.split("\n").filter((l) => l.startsWith("- "))).toEqual([expect.stringMatching(/^- slide 1 .*it says "36 minutes = 0\.36 h", and 36 minutes is 0\.6 h\./u)]);
});

it("names one in a line that was changed beside it, and none in a line nobody touched", async () => {
  const was = "36 minutes = 0.36 h, at 30p an hour.";
  expect(await said("36 minutes = 0.36 h, at 32p an hour.", was)).toEqual([expect.stringContaining('it says "36 minutes = 0.36 h", as it did before, and 36 minutes is 0.6 h')]);
  expect(await said(was, was)).toEqual([]);
});

it.each(["36 minutes = 0.6 h a day", "90 minutes (1.30 hours) a day", "4 minutes = 0.0667 h", "a shift of 50 minutes (1 hour)", "fill it to 3/4 inch (2 cm)", "2 weeks (10 days) of rest", "a pint (1 pint/500 ml) of oil", "3 ft (1 m) of hose", "1½ hours (90 minutes) a day"])("says nothing of %s", async (line) => {
  expect(await said(`The pump needs ${line}.`)).toEqual([]);
});

it.each(["2 hours (15 minutes of it for questions)", "8 m (30 cm more than the old one) of hose", "3 hours (90 minutes for families) a day"])("takes what is told of a part or a difference in brackets for no conversion: %s", async (line) => {
  expect(await said(`The pump needs ${line}.`)).toEqual([]);
});
