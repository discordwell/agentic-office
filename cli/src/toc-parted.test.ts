// The entries of a table of contents part a heading's number from its words as the file's old ones do, by a tab or by
// a space, whether the number is typed in the heading or its list gives it: a new entry's too, and an old one whose
// number the save moves. A tab before the numbers stays before each. A tab more or less moves the words, or the page
// number, to another place on the page.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { atEnd } from "./testing/loan-terms.ts";
import { PAGE_BREAK, para, toc, withTocStyles, writtenEntries } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { withStyles } from "./testing/word.ts";

afterEach(removeCopies);

/** An entry's number and words with a tab between them, as its run holds them. */
const tabbed = (number: string, words: string): string =>
  `${number}</w:t><w:tab/><w:t xml:space="preserve">${words}`;

/** House rules under these headings in `style`, their table of contents reading `entries`. "Rule Head" is numbered. */
function rules(style: "Heading1" | "RuleHead", headings: readonly string[], entries: readonly string[], { label = "Section %1", after = "" } = {}): string {
  const file = withTocStyles(
    wordMadeFile(
      "Boat house rules.docx",
      [
        toc(entries.map((e) => [1, e, "2"] as const)),
        PAGE_BREAK,
        ...headings.flatMap((h) => [para(h, style), para(`The keeper sees to ${h}.`)]),
        after,
      ].join(""),
      {
        numbering: {
          abstracts:
            `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="RuleHead"/><w:suff w:val="space"/><w:lvlText w:val="${label}"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>`,
          nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
        },
      },
    ),
  );
  withStyles(
    file,
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="RuleHead"><w:name w:val="Rule Head"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>',
  );
  return file;
}

async function savedEntries(file: string, edit: (lines: string[]) => string[]): Promise<string[]> {
  await runAo(["open", file], {});
  editBody(file, edit);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return writtenEntries(file);
}

it("a number typed in the headings keeps the tab the old entries have after it, a new one's too", async () => {
  const file = rules(
    "Heading1",
    ["1. Boats", "Schedule 1 Fees", "A1 Forms"],
    [tabbed("1.", "Boats"), tabbed("Schedule 1", "Fees"), tabbed("A1", "Forms")],
  );
  const news = ["# B2 Lists", "A list hangs by the door.", "# Schedule 2 Keys", "Two keys are kept."];
  expect(await savedEntries(file, inserted("The keeper sees to Schedule 1 Fees.", ...news))).toEqual([
    "1 1.⇥Boats⇥2",
    "1 Schedule 1⇥Fees⇥2",
    "1 B2⇥Lists⇥2",
    "1 Schedule 2⇥Keys⇥2",
    "1 A1⇥Forms⇥2",
  ]);
});

it("a list's number keeps the space the old entries have after it, a moved one's too", async () => {
  const file = rules("RuleHead", ["Boats", "Oars"], ["Section 1 Boats", "Section 2 Oars"]);
  const added = inserted("The keeper sees to Boats.", "# Ropes", "Ropes are dried.");
  expect(await savedEntries(file, added)).toEqual([
    "1 Section 1 Boats⇥2",
    "1 Section 2 Ropes⇥2",
    "1 Section 3 Oars⇥2",
  ]);
});

it("a tab before the old entries' numbers stands before a new one's and a moved one's", async () => {
  const typed = rules("Heading1", ["1. Boats", "Forms"], [`</w:t><w:tab/><w:t>${tabbed("1.", "Boats")}`, "Forms"]);
  const more = inserted("The keeper sees to 1. Boats.", "# 2. Lists", "A list hangs by the door.", "# Keys", "Two.");
  expect(await savedEntries(typed, more)).toEqual([
    "1 ⇥1.⇥Boats⇥2",
    "1 ⇥2.⇥Lists⇥2",
    "1 Keys⇥2",
    "1 Forms⇥2",
  ]);
  const listed = rules(
    "RuleHead",
    ["Boats", "Oars"],
    ["Section 1 Boats", "Section 2 Oars"].map((e) => `</w:t><w:tab/><w:t xml:space="preserve">${e}`),
  );
  expect(await savedEntries(listed, inserted("The keeper sees to Boats.", "# Ropes", "Ropes are dried."))).toEqual([
    "1 ⇥Section 1 Boats⇥2",
    "1 ⇥Section 2 Ropes⇥2",
    "1 ⇥Section 3 Oars⇥2",
  ]);
});

it("headings no old entry numbers have a typed number with its space and a list's with a tab", async () => {
  const typed = rules("Heading1", ["Boats", "Oars"], ["Boats", "Oars"]);
  const added = inserted("The keeper sees to Boats.", "# 24 hours", "The day starts at noon.");
  expect(await savedEntries(typed, added)).toEqual(["1 Boats⇥2", "1 24 hours⇥2", "1 Oars⇥2"]);
  const listed = rules("RuleHead", ["Boats"], ["[Heading]"]);
  expect(await savedEntries(listed, atEnd("The end."))).toEqual(["1 Section 1⇥Boats⇥2"]);
});

it("a line of a heading's own words is no entry where the list writes the heading's number in a form of its own", async () => {
  const file = rules("RuleHead", ["Boats", "Oars"], [tabbed("1", "Boats"), tabbed("2", "Oars")], { label: "%1:", after: para("Boats") });
  const added = inserted("The keeper sees to Boats.", "# Ropes", "Ropes are dried.");
  expect(await savedEntries(file, added)).toEqual(["1 1⇥Boats⇥2", "1 2⇥Ropes⇥2", "1 3⇥Oars⇥2"]);
});
