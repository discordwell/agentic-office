// ao check on a Word file whose header or footer holds a page number as typed figures; and nothing for a field, a file
// of one page, or other figures there.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { begin, fld, PAGE_BREAK, para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const TWO = para("Boats moor by the stern.") + PAGE_BREAK + para("Fees are due each month.");
const file = (header: string, body = TWO): string => wordFile("Rules.docx", body, header);

it("names a page number typed as figures, with the old file and without it", async () => {
  const now = file(para("Mooring rules | Page 1 of 4"));
  const said =
    '- the header: "Page 1 of 4" is typed there, so every page shows that same number. Put a PAGE field in place of the figure, and a NUMPAGES field in place of a count of the pages.';
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, file(para("Mooring rules")))).toContain(said);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("says nothing of a field, of a file of one page, or of other figures", async () => {
  expect(await findings(file(`<w:p>${run("Page ")}${begin(" PAGE ")}${run("1")}${fld("end")}</w:p>`))).toEqual([]);
  expect(await findings(file(para("Page 1"), para("Boats moor by the stern.")))).toEqual([]);
  expect(await findings(file(para("Mooring rules 2027")))).toEqual([]);
});
