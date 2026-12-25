// ao check on a section that is set to landscape while its page is as high as an upright one.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function pages(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("landscape"));
}
const sect = (size: string): string => `<w:sectPr><w:pgSz ${size}/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
const [UPRIGHT, WIDE, HALF] = ['w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906" w:orient="landscape"', 'w:w="11906" w:h="16838" w:orient="landscape"'];
const sails = para("The sails hang from the beam until they are dry.");
const loft = (first: string, last: string): string => wordFile("Loft.docx", `${sails}<w:p><w:pPr>${sect(first)}</w:pPr></w:p>${sails}${sect(last)}`);

it("names a section that is called landscape and whose page is upright", async () => {
  expect(await pages(loft(UPRIGHT, HALF))).toEqual([
    "- the pages of section 2: they are set to landscape, but are 8.3 in wide and 11.7 in high, so they stand upright. Swap the two (python-docx: section.page_width, section.page_height = section.page_height, section.page_width).",
  ]);
  expect(await pages(loft(HALF, HALF))).toEqual([expect.stringMatching(/^- the pages of sections 1 and 2: they are set/u)]);
});

it("says nothing of a page that is wide, or of one that was so before", async () => {
  expect(await pages(loft(UPRIGHT, WIDE))).toEqual([]);
  expect(await pages(loft(UPRIGHT, HALF), loft(UPRIGHT, HALF))).toEqual([]);
});
