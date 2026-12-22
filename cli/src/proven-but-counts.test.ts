// What a save writes after the agent's own changes, the page count in a header and the table of contents' entries, is
// left out of what its receipt proves unchanged, where it said "every other block, headers and footers" of them too.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { begin, drawing, fld, para, run, SETUP, toc, withTocStyles } from "./testing/toc.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const LINE = "The kiln is lit on Mondays.";
/** Pottery notes whose header stores `count` pages, with a table of contents that lists `entry` where given. */
function pottery(count: string, entry?: string): string {
  const list = entry === undefined ? "" : toc([[1, entry, "1"]]);
  return withTocStyles(
    wordFileWithParts(
      "Pottery notes.docx",
      `${list}${para("Firing", "Heading1")}${para(LINE)}<w:sectPr><w:headerReference w:type="default" r:id="rIdHead1"/>${SETUP}</w:sectPr>`,
      [
        {
          id: "rIdHead1",
          file: "header1.xml",
          kind: "header",
          blocks: `<w:p>${run("Pages: ")}${begin(" NUMPAGES ")}${run(count)}${fld("end")}</w:p>`,
        },
      ],
    ),
  );
}
/** What the receipt of a save of one word proves unchanged, in a file laid out as two pages. */
async function proven(file: string): Promise<string> {
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.map((l) => l.replace("Mondays", "Tuesdays")));
  const saved = await runAo(["save", file], drawing([["Firing"], ["The kiln is lit on Tuesdays."]]));
  expect(saved.exit, saved.text).toBe(0);
  return /^Proven unchanged: (.*)$/mu.exec(saved.text)?.[1] ?? saved.text;
}

describe("what a receipt proves unchanged", () => {
  it("leaves out the page count the save wrote in a header", async () => {
    expect(await proven(pottery("9"))).toMatch(
      /^every other block, headers and footers but for the page count,/u,
    );
  });

  it("names the headers and footers whole where the count was right", async () => {
    expect(await proven(pottery("2"))).toMatch(/^every other block, headers and footers,/u);
  });

  it("leaves out the table of contents the save brought to its headings", async () => {
    expect(await proven(pottery("2", "Glazing"))).toMatch(
      /^every other block but for the table of contents, headers and footers,/u,
    );
  });
});
