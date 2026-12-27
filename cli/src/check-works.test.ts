// ao check on a text that cites works: numbers that lead to another work since the list of references moved, and
// citations and entries without each other.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { isSure } from "./check/turn-end.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const file = (text: readonly string[], works: readonly string[]): string =>
  wordFile("Paper.docx", [para("Piers in salt water", "Heading1"), ...text.map((l) => para(l)), para("References", "Heading1"), ...works.map((l) => para(l))].join(""));
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const [berg, lind, strand, ode, heron] = [
  "Berg, T. (2019). Piles in soft ground. Quay Press.",
  "Lind, M. (2021). Oak and tide. Quay Press.",
  "Strand, P. (2022). Paint and salt. Quay Press.",
  "Ode, I. (2017). Dredging small basins. Quay Press.",
  "Heron, K. (2020). Mooring rings. Quay Press.",
] as const;
const numbered = (...works: readonly string[]): string[] => works.map((w, k) => `[${k + 1}] ${w}`);
const TEXT = ["Soft ground needs longer piles [1].", "Oak lasts longest below the tide line [2], and paint does not help there [3, 4]."];
const OLD = [TEXT, numbered(berg, lind, strand, ode)] as const;

it("names a number that leads to another work since a new entry pushed its own along", async () => {
  expect(await said(file([...TEXT, "Rings rust within ten years [2]."], numbered(berg, heron, lind, strand, ode)), file(...OLD))).toEqual([
    '- the text ("…below the tide line [2], and paint does not help…"): "[2]" cited "Lind, M. (2021). Oak and tide. Quay Press.", and "References" has "Heron, K. (2020). Mooring rings. Quay Press." under 2 now; the same goes for 2 more citations. Give each citation the number its work has now: 2 is 3, 3 is 4, 4 is 5.',
  ]);
  // Half of the numbers went along: the rest is named.
  const half = [TEXT[0] ?? "", "Oak lasts longest below the tide line [3], and paint does not help there [3, 4].", "Rings rust within ten years [2]."];
  expect(await said(file(half, numbered(berg, heron, lind, strand, ode)), file(...OLD))).toEqual([expect.stringContaining('"[3, 4]" cited "Strand, P. (2022). Paint and salt. Quay Press."')]);
  expect(isSure({ key: "untrue works moved p3 [2]", rank: 1 })).toBe(true);
});

it("says nothing where the numbers went along, or where another work was put in one's place", async () => {
  const along = ["Soft ground needs longer piles [1].", "Oak lasts longest below the tide line [3], and paint does not help there [4, 5].", "Rings rust within ten years [2]."];
  expect(await said(file(along, numbered(berg, heron, lind, strand, ode)), file(...OLD))).toEqual([]);
  expect(await said(file(TEXT, numbered(berg, heron, strand, ode)), file(...OLD))).toEqual([]);
});

it("names a citation without an entry, by its number or by its name and year", async () => {
  expect(await said(file([...TEXT, "Rings rust within ten years [5]."], OLD[1]), file(...OLD))).toEqual([
    '- the text ("Rings rust within ten years [5]."): "[5]" has no entry in "References". Put the work into "References", or, where nobody gave its particulars, name it in your reply.',
  ]);
  const text = ["Soft ground needs longer piles (Berg, 2019).", "Lind (2021) found that oak lasts longest, and paint does not help (Ode, 2017; Strand, 2022)."];
  const old = file(text, [berg, lind, ode, strand]);
  expect(await said(file(text, [berg, lind.replace("2021", "2020"), ode, strand]), old)).toEqual([
    '- the text ("Lind (2021) found that oak lasts…"): "Lind (2021)" has no entry in "References", which has "Lind, M. (2020). Oak and tide. Quay Press.". Make the two agree by the work itself.',
  ]);
});

it("names an entry that no sentence cites any more where each had its citation", async () => {
  const now = [TEXT[0] ?? "", "Oak lasts longest below the tide line [2], and paint does not help there [3]."];
  expect(await said(file(now, OLD[1]), file(...OLD))).toEqual([
    '- the text ("[4] Ode, I. (2017). Dredging small basins. Quay Press."): "Ode, I. (2017). Dredging small basins. Quay …" stands in "References", and no sentence cites it any more. Take it out of "References" and number the rest anew, in the text too, or cite it where it belongs.',
  ]);
  const read = file(TEXT, numbered(berg, lind, strand, ode, heron));
  expect(await said(file(now, numbered(berg, lind, strand, ode, heron)), read)).toEqual([]);
});

it("does not tell to take out a work that is new to the list and not cited", async () => {
  expect(await said(file(TEXT, numbered(berg, lind, strand, ode, heron)), file(...OLD))).toEqual([
    '- the text ("[5] Heron, K. (2020). Mooring rings. Quay Press."): "Heron, K. (2020). Mooring rings. Quay Press." stands in "References", and no sentence cites it. Cite it where it belongs, or name it in your reply as not cited.',
  ]);
});
