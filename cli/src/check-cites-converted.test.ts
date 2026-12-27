// ao check on citations turned from numbers into authors and years, or the other way: each place cites what it cited.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NUMBERS = [
  "[1]\tTern I, Alder K. Moss on orchard walls after wet springs. Orchard Notes. 2019;4(2):11-19.",
  "[2]\tTern I, Alder K. Lichen on orchard walls before dry summers. Orchard Notes. 2019;4(3):31-40.",
  "[3]\tHeron P. Gates, beds and the draining of clay slopes. Clay and Slope. 2021;7:3-12.",
  "[4]\tOsprey M, Teal A. Counting apples by weight rather than by basket. Harvest Letters. 2016;1:55-61.",
];
const NAMES = [
  "Heron, P. (2021). Gates, beds and the draining of clay slopes. Clay and Slope, 7, 3–12.",
  "Osprey, M., & Teal, A. (2016). Counting apples by weight rather than by basket. Harvest Letters, 1, 55–61.",
  "Tern, I., & Alder, K. (2019a). Lichen on orchard walls before dry summers. Orchard Notes, 4(3), 31–40.",
  "Tern, I., & Alder, K. (2019b). Moss on orchard walls after wet springs. Orchard Notes, 4(2), 11–19.",
];
const line = (t: string): string => para(t.replaceAll("&", "&amp;"));
const paper = (text: readonly string[], list: readonly string[]): string => wordFile("Walls.docx", `${para("Walls and what grows on them", "Title")}${text.map(line).join("")}${para("References", "Heading1")}${list.map(line).join("")}`);
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("where it cited"));
}
const OLD = ["Walls grow moss in wet years [1,3] and lichen in dry ones [2].", "Weight tells more than baskets do [1–4]."];
const RIGHT = ["Walls grow moss in wet years (Heron, 2021; Tern & Alder, 2019b) and lichen in dry ones (Tern & Alder, 2019a).", "Weight tells more than baskets do (Heron, 2021; Osprey & Teal, 2016; Tern & Alder, 2019a, 2019b)."];

it("names a work put into a place that did not cite it, and one left out", async () => {
  const [, last = ""] = RIGHT;
  expect(await said(paper(["Walls grow moss in wet years (Heron, 2021; Tern & Alder, 2019a, 2019b) and lichen in dry ones.", last], NAMES), paper(["Walls grow moss in wet years [1,3] and lichen in dry ones.", OLD[1] ?? ""], NUMBERS))).toEqual([
    expect.stringContaining('(Heron, 2021; Tern & Alder, 2019a, 2019b) and lichen in dry ones."): where it cited [1,3], it cites Tern 2019a (it was [2]) as well now. Cite there the works that it cited, or, where that was asked for, name it in your reply.'),
  ]);
  expect(await said(paper([RIGHT[0] ?? "", "Weight tells more than baskets do (Heron, 2021; Tern & Alder, 2019a, 2019b)."], NAMES), paper(OLD, NUMBERS))).toEqual([expect.stringContaining("where it cited [1–4], Osprey 2016 (it was [4]) is no longer cited")]);
});

it("says nothing where each place cites the same works, a new one among them, and reads numbers put for names", async () => {
  expect(await said(paper(RIGHT, NAMES), paper(OLD, NUMBERS))).toEqual([]);
  const more = "Teal, A. (2024). Baskets once more. Harvest Letters, 9, 1–8.";
  expect(await said(paper([RIGHT[0] ?? "", "Weight tells more than baskets do (Heron, 2021; Osprey & Teal, 2016; Teal, 2024; Tern & Alder, 2019a, 2019b)."], [...NAMES, more]), paper(OLD, NUMBERS))).toEqual([]);
  expect(await said(paper(OLD, NUMBERS), paper(RIGHT, NAMES))).toEqual([]);
  expect(await said(paper(["Walls grow moss in wet years [1,4] and lichen in dry ones [2].", OLD[1] ?? ""], NUMBERS), paper(RIGHT, NAMES))).toEqual([expect.stringContaining("it cites Osprey 2016 ([4]) as well now, and Heron 2021 ([3]) is no longer cited")]);
});
