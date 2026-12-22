// The page numbers of a table of contents whose pages a save cannot know, as the file's face is not installed and its
// drawing in another ends the pages elsewhere, or no LibreOffice is there: each entry keeps the number it had, found
// by its heading's words, whatever number the heading has now; a new heading takes one only where the entries on both
// sides of it show the same; and the receipt says in one line that Word brings them up to date, or nothing where no
// heading stands on another page.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { facedPages } from "./testing/faced-pdf.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { PAGE_BREAK, para, toc, withTocStyles, writtenEntries, type Line } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { withStyles, wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const F9 = "tell the user to click in it in Word and press F9.";
const HEADINGS: readonly Line[] = [
  [1, "Summary", "2"],
  [1, "Tides", "3"],
  [1, "Costs", "3"],
];

/** A report set in Fernhill Roman, a face no machine has, its headings on the pages Word gave them. */
const report = (): string => {
  const face = '<w:rPr><w:rFonts w:ascii="Fernhill Roman" w:hAnsi="Fernhill Roman"/></w:rPr>';
  const body = [
    para("Contents"),
    toc(HEADINGS),
    PAGE_BREAK,
    ...HEADINGS.flatMap(([, words]) => [para(words, "Heading1"), para(`Words of the part ${words}.`)]),
  ].join("");
  return withTocStyles(wordFile("Report.docx", body.replaceAll("<w:r><w:t", `<w:r>${face}<w:t`)));
};

/** Pages drawn in `font`, each a list of its lines. */
const drawnIn = (font: string, pages: readonly (readonly string[])[]): Uint8Array =>
  facedPages(pages.map((lines) => lines.map((l) => [font, l] as const)));
const CONTENTS = ["Contents", "Summary 2", "Tides 3", "Costs 3"];
/** The report as another face draws it: each heading a page of its own. */
const elsewhere = (summary = "Words of the part Summary."): string[][] => [
  CONTENTS,
  ["Summary", summary],
  ["Tides", "Words of the part Tides."],
  ["Costs", "Words of the part Costs."],
];

/** The report's save once each line `from` reads `to`, LibreOffice drawing the new file as `now`, the old as `was`. */
async function savedAs(
  from: string,
  to: string,
  drawn: readonly Uint8Array[],
): Promise<{ readonly entries: string[]; readonly text: string }> {
  const file = report();
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.flatMap((l) => l.replace(from, to).split("\n")));
  const saved = await runAo(["save", file], drawn.length === 0 ? {} : cannedSoffice(drawn).env);
  expect(saved.exit, saved.text).toBe(0);
  return { entries: writtenEntries(file), text: saved.text };
}
const KEPT = ["1 Summary⇥2", "1 Tides⇥3", "1 Costs⇥3"];
const NEW = "New words of the part Summary.";

describe("a table of contents in a file whose face is not installed", () => {
  it("keeps its page numbers, and says nothing, where no heading moved to another page", async () => {
    const { entries, text } = await savedAs("Words of the part Summary.", NEW, [
      drawnIn("LiberationSerif", elsewhere(NEW)),
      drawnIn("LiberationSerif", elsewhere()),
    ]);
    expect(entries).toEqual(KEPT);
    expect(text).not.toMatch(/table of contents(?:'| was| keeps)/u);
  });

  it("keeps them, and says so, where a heading may stand on another page now", async () => {
    const [first = [], summary = [], ...rest] = elsewhere(NEW);
    const { entries, text } = await savedAs("Words of the part Summary.", NEW, [
      drawnIn("LiberationSerif", [first, summary, ["and more of them"], ...rest]),
      drawnIn("LiberationSerif", elsewhere()),
    ]);
    expect(entries).toEqual(KEPT);
    expect(text).toContain(
      `The table of contents keeps the page numbers it had, though headings may stand on other pages now. "Fernhill Roman" is not installed here, so ao cannot tell where its pages end: ${F9}`,
    );
  });

  it("keeps each heading's with a heading renamed, one put in and one taken out", async () => {
    const drawn = [drawnIn("LiberationSerif", elsewhere())];
    expect((await savedAs("# Tides", "# Tides and wind", drawn)).entries).toEqual([
      "1 Summary⇥2",
      "1 Tides and wind⇥3",
      "1 Costs⇥3",
    ]);
    const within = await savedAs("# Costs", "# Weather\nWords of the weather.\n# Costs", drawn);
    expect(within.entries).toEqual(["1 Summary⇥2", "1 Tides⇥3", "1 Weather⇥3", "1 Costs⇥3"]);
    expect(within.text).toContain(
      `The table of contents was updated to the headings, each with the page number it had. "Fernhill Roman" is not installed here, so ao cannot tell where its pages end: ${F9}`,
    );
  });

  it("shows no number for a new heading whose page nothing tells, and names it", async () => {
    const { entries, text } = await savedAs("# Tides", "# Weather\nWords of the weather.\n# Tides", [
      drawnIn("LiberationSerif", elsewhere()),
    ]);
    expect(entries).toEqual(["1 Summary⇥2", "1 Weather", "1 Tides⇥3", "1 Costs⇥3"]);
    expect(text).toContain('In the table of contents "Weather" has no page number yet.');
  });

  it("takes the pages as drawn where the face is there", async () => {
    const { entries, text } = await savedAs("Words of the part Summary.", NEW, [
      drawnIn("FernhillRoman", elsewhere(NEW)),
    ]);
    expect(entries).toEqual(["1 Summary⇥2", "1 Tides⇥3", "1 Costs⇥4"]);
    expect(text).toContain("The table of contents' page numbers were brought to the pages as LibreOffice lays them out.");
  });
});

it("keeps each heading's page number with no LibreOffice, though the headings' own numbers changed", async () => {
  const numbering = {
    abstracts:
      '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Clause"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
    nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
  };
  const file = wordMadeFile(
    "Terms.docx",
    [
      para("Contents"),
      toc([
        [1, "1. Supply", "2"],
        [1, "2. Price", "4"],
        [1, "3. Ending", "7"],
      ]),
      ...["Supply", "Price", "Ending"].flatMap((w) => [para(w, "Clause"), para(`Words on ${w}.`)]),
    ].join(""),
    { numbering },
  );
  withStyles(
    file,
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Clause"><w:name w:val="Clause"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>',
  );
  withTocStyles(file);
  await runAo(["open", file], {});
  editBody(file, (lines) =>
    lines.flatMap((l) =>
      l.endsWith("⟩ Price") ? [l.replace("Price", "Delivery"), "Words on delivery.", l] : [l],
    ),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(writtenEntries(file)).toEqual(["1 1. Supply⇥2", "1 2. Delivery", "1 3. Price⇥4", "1 4. Ending⇥7"]);
  expect(saved.text).toContain(`In the table of contents "2. Delivery" has no page number yet: ${F9}`);
});
