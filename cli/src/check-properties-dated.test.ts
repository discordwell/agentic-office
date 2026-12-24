// ao check on the title property of a file made from last year's, which still gives last year.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { para, table } from "./testing/untrue.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TITLE = "Stall plan: Marrow Fair 2031";
function plan(year: number, title: string, more = ""): string {
  const body = [para("Stall plan"), table(`Event | Marrow Fair ${year}`, "Stalls | 41"), para("Each stall has one table and two chairs."), more].join("");
  return wordFile(`Stall plan ${year}.docx`, body, para(`Marrow Fair ${year}, stall plan`), title);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("File, Info"));
}

it("names a title that still gives the year before, where the text gives another in the same words", async () => {
  expect(await said(plan(2032, TITLE), plan(2031, TITLE))).toEqual([
    '- the file: its title (File, Info) still says "Marrow Fair 2031", where its text now says "Marrow Fair 2032". Write that there too (python-docx: `doc.core_properties.title = "Stall plan: Marrow Fair 2032"`, then save).',
  ]);
  expect(await said(plan(2032, "Stall plan: Marrow Fair 2032"), plan(2031, TITLE))).toEqual([]);
});

it("says nothing where the text gives the old year in those words still", async () => {
  const more = para("The rows stand as at the Marrow Fair 2031.");
  expect(await said(plan(2032, TITLE, more), plan(2031, TITLE))).toEqual([]);
});
