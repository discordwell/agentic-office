// ao check on a part that a text names by its heading, once the heading has other words or is gone. Named where the text
// leads there by that name; not where the name stays on another heading, nor where the words are only words.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const file = (words: string, heads: readonly string[]): string =>
  wordFile("Quay.docx", `${para("The boats", "Heading1")}${para(words)}${heads.map((h, k) => `${para(h, "Heading2")}${para(k === 0 ? "Two hands hold each boat by the bow." : "It dries for a day before the boats go out.")}`).join("")}`);
async function said(words: string, heads: readonly string[], now = words): Promise<string[]> {
  const { text } = await runAo(["check", file(now, heads), "--against", file(words, ["Mooring", "Tar and oil"])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("Mooring"));
}
const RENAMED = ["Ropes and rings", "Tar and oil"];

it("names a part led to by the heading it had", async () => {
  for (const words of ['As the section "Mooring" says, the boats lie at the long quay.', "See “Mooring” below for the ropes.", "The ropes are in the section Mooring."]) {
    expect(await said(words, RENAMED)).toEqual([`- the text ("${words}"): it names "Mooring", and that heading reads "Ropes and rings" now. Write the name it has now.`]);
  }
});

it("names a part whose heading is gone", async () => {
  expect(await said("The ropes are in the section Mooring.", ["Tar and oil"])).toEqual([expect.stringContaining('it names "Mooring", and no heading has that name any more.')]);
});

it("says nothing where the name was brought along, stands on another heading or is a word of the text", async () => {
  expect(await said("The ropes are in the section Mooring.", RENAMED, "The ropes are in the section Ropes and rings.")).toEqual([]);
  expect(await said("The ropes are in the section Mooring.", ["Tar and oil", "Mooring"])).toEqual([]);
  expect(await said("Mooring takes two hands.", RENAMED)).toEqual([]);
});

it("reads a heading that holds quotation marks and other signs", async () => {
  const signs = 'Ropes "by the ring" (2 [spare] + 1/2)';
  const read = async (heads: readonly string[]): Promise<string> => (await runAo(["check", file(`See “${signs}” for the knots.`, heads), "--against", file(`See “${signs}” for the knots.`, [signs, "Tar and oil"])], { PATH: "" })).text;
  expect(await read(["Knots", "Tar and oil"])).toContain('and that heading reads "Knots" now.');
});
