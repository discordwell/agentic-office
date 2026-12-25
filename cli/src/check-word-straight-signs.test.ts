// ao check on a Word file whose apostrophes and quotation marks were all curly, with new words typed straight.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const OLD = [
  "The ferry’s crew sleeps aboard. The skipper’s cabin is aft.",
  "The boatyard’s slip takes “small” hulls, and the harbourmaster’s “long” berth the rest.",
  "The crew calls them “the cradle” and “the wall”.",
];
const file = (lines: readonly string[]): string => wordFile("Ferry berths.docx", lines.map((l) => para(l)).join(""));

async function findings(now: readonly string[], old: readonly string[]): Promise<string[]> {
  const { text } = await runAo(["check", file(now), "--against", file(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names new words typed with straight signs where the file had curly ones alone", async () => {
  expect(await findings([...OLD, "The winter crew's bunks are ashore."], OLD)).toEqual([
    `- the text: the new words have a straight apostrophe (') where the file had curly ones alone: "The winter crew's bunks are ashore.". Type it curly, as the rest of the file has them.`,
  ]);
  expect(await findings([...OLD, 'The old berth is now "the pound" on the chart.'], OLD)).toEqual([
    '- the text: the new words have straight quotation marks (") where the file had curly ones alone: "…old berth is now "the pound" on…". Type them curly, as the rest of the file has them.',
  ]);
});

it("says nothing where the file had straight ones too, too few to tell, or where the straight ones are no such signs", async () => {
  expect(await findings([...OLD, "The old crew's oars.", "The winter crew's bunks are ashore."], [...OLD, "The old crew's oars."])).toEqual([]);
  expect(await findings([OLD[0] ?? "", "The winter crew's bunks are ashore."], [OLD[0] ?? ""])).toEqual([]);
  expect(await findings([...OLD, 'The gap is 5\'6" wide, and the plank 12" thick.', 'Set berth = "wall" in the plan.'], OLD)).toEqual([]);
});
