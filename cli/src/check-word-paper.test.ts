// ao check on a new Word file on US Letter paper, which python-docx begins each file on, though its amounts are in pounds.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { editMain, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LETTER = ["12240", "15840"] as const;
interface Made {
  readonly lines?: readonly string[];
  readonly author?: string;
  readonly paper?: readonly [string, string];
}

/** A paper on two boats, as a script writes it from nothing. */
function paper({ lines = ["The dinghy costs £1,240 to mend.", "The punt costs £310, and £95 a year after that."], author = "python-docx", paper: [w, h] = LETTER }: Made = {}): string {
  const name = wordFile("Boats.docx", lines.map((l) => para(l)).join(""), undefined, "Boats", { author });
  editMain(name, (xml) => xml.replace(/<w:pgSz [^>]*\/>/gu, `<w:pgSz w:w="${w}" w:h="${h}"/>`));
  return name;
}
async function said(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("US Letter"));
}

it("names the paper nobody chose, with how to set the other", async () => {
  const line = (money: string, size: string): string =>
    `- the file: its pages are US Letter, on which python-docx begins every file, and its amounts are in ${money}. Make them A4 before a table is added, which takes its width from the page (\`section.page_width, section.page_height = ${size}\`).`;
  expect(await said(paper())).toEqual([line("pounds", "Mm(210), Mm(297)")]);
  expect(await said(paper({ lines: ["Die Jolle kostet 1.240 €, der Kahn 310 €."], paper: ["15840", "12240"] }))).toEqual([line("euros", "Mm(297), Mm(210)")]);
});

it("is silent on A4, on amounts in dollars, on one amount alone, on a file of another make and on one that was so before", async () => {
  expect(await said(paper({ paper: ["11906", "16838"] }))).toEqual([]);
  expect(await said(paper({ lines: ["The dinghy costs £1,240 ($1,600) to mend.", "The punt costs £310."] }))).toEqual([]);
  expect(await said(paper({ lines: ["The dinghy costs £1,240 to mend."] }))).toEqual([]);
  expect(await said(paper({ author: "Ines Falk" }))).toEqual([]);
  expect(await said(paper(), copied(paper(), "Old boats.docx"))).toEqual([]);
});
