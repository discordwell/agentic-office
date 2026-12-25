// A document whose page numbers or footers are typed in its text, each above a page break, as one made from a PDF
// holds them: a line a session adds to a full page pushes the typed number onto a page of its own. The save's receipt
// and ao look say so, with the session's line and how much to take back, and say nothing of a page that was so before.
// A stand-in soffice draws the pages: the saved file's first, then those of the file as the session first read it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { para, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const PAGES = [
  ["Boots are left on the rack.", "The stove is lit at dusk.", "Blankets are aired weekly."],
  ["Lamps are trimmed by noon.", "The well is covered at night.", "Kindling is stacked indoors."],
  ["The gate is shut after nine.", "Bread is baked on Fridays.", "The bell is rung for meals."],
];
const NEW = "The kettle is descaled each month.";
type Foot = (page: number) => string;
const NUMBER: Foot = (page) => `- ${page} -`;
const FOOTER: Foot = () => "Bothy rules, spring printing";

const breaks = (text: string): string =>
  para(text).replace("</w:p>", '<w:r><w:br w:type="page"/></w:r></w:p>');
const bothy = (foot: Foot, look = (xml: string): string => xml): string =>
  wordFile(
    "Bothy.docx",
    look(
      PAGES.map((lines, i) => {
        const last = foot(i + 1);
        return `${lines.map((l) => para(l)).join("")}${i < 2 ? breaks(last) : para(last)}`;
      }).join(""),
    ),
  );
/** The pages as the file came: each page's lines over its typed foot. */
const came = (foot: Foot): string[][] => PAGES.map((lines, i) => [...lines, foot(i + 1)]);
/** The pages with NEW on page 2 and the last `over` lines of that page, its foot among them, pushed onto the next. */
function pushed(foot: Foot, over: number): string[][] {
  const [one = [], two = [], three = []] = came(foot);
  const long = [two[0] ?? "", NEW, ...two.slice(1)];
  return [one, long.slice(0, -over), long.slice(-over), three];
}
const drawn = (...layouts: string[][][]): NodeJS.ProcessEnv => cannedSoffice(layouts.map(textPdf)).env;
const anchorOf = (file: string, words: string): string =>
  /^\{([0-9a-z]{6})\}/u.exec(bodyLines(file).find((l) => l.includes(words)) ?? "")?.[1] ?? "";
/** What the text says of page 3, but its line in ao look's list of pages. */
const ofPage3 = (text: string): string[] =>
  text.split("\n").filter((l) => /\bpage 3:? (?:it )?holds only/u.test(l));

/** NEW added to page 2 and saved, the saved file drawn as `now` and the file as it came as `was`: the two answers. */
async function told(foot: Foot, now: string[][], was: string[][], file = bothy(foot)) {
  await runAo(["open", file], {});
  editBody(file, inserted("Lamps are trimmed", NEW));
  const saved = await runAo(["save", file], drawn(now, was));
  expect(saved.text).toContain("Saved Bothy.docx: 1 change");
  const looked = await runAo(["look", file], drawn(now, was));
  return { file, saved: ofPage3(saved.text), looked: ofPage3(looked.text) };
}

describe("a page a session's line left with a typed page number alone", () => {
  it("is named by the save and by ao look, with the number, the session's line and how much to take back", async () => {
    const { file, saved, looked } = await told(NUMBER, pushed(NUMBER, 1), came(NUMBER));
    const said = `holds only the typed page number "- 2 -", {${anchorOf(file, "- 2 -")}}, pushed off page 2 by this session's line {${anchorOf(file, NEW)}}: make room for 1 line more on page 2: a little off each gap between its paragraphs, so that none closes, or its text a little smaller.`;
    expect(saved).toEqual([`As LibreOffice lays the pages out, page 3 ${said}`]);
    expect(looked).toEqual([`page 3: it ${said}`]);
  });

  it("is named where a typed footer line stands alone", async () => {
    const { file, saved, looked } = await told(FOOTER, pushed(FOOTER, 1), came(FOOTER));
    expect([...saved, ...looked]).toHaveLength(2);
    for (const l of [...saved, ...looked]) {
      expect(l).toContain('holds only the typed footer line "Bothy rules, spring printing"');
      expect(l).toContain(`by this session's line {${anchorOf(file, NEW)}}`);
    }
  });

  it("is named where the page's last line went over with the number", async () => {
    const { saved, looked } = await told(NUMBER, pushed(NUMBER, 2), came(NUMBER));
    expect([...saved, ...looked]).toHaveLength(2);
    for (const l of [...saved, ...looked]) {
      expect(l).toContain("holds only the last line of page 2's text and the typed page number");
      expect(l).toContain("make room for 2 lines more on page 2");
    }
  });

  it("is told of the space its page can give back: an empty line, and lines with space of their own", async () => {
    const well = para("The well is covered at night.");
    const file = bothy(NUMBER, (xml) =>
      xml.replace(
        well,
        `<w:p/>${well.replace("<w:p>", '<w:p><w:pPr><w:spacing w:after="60"/></w:pPr>')}`,
      ),
    );
    const { looked } = await told(NUMBER, pushed(NUMBER, 1), came(NUMBER), file);
    const lines = bodyLines(file);
    const spaced = anchorOf(file, "The well is covered");
    const empty = /^\{(\w{6})\}/u.exec(lines[lines.findIndex((l) => l.includes(spaced)) - 1] ?? "")?.[1];
    expect(looked).toHaveLength(1);
    expect(looked[0]).toContain(
      `its text a little smaller, or take out the empty line {${empty ?? ""}} there, or take space off lines there that have their own, as {${spaced}} has [3 pt after].`,
    );
  });

  it("is not named where the number stood alone when the session began", async () => {
    const [one = [], two = [], three = []] = came(NUMBER);
    const alone = [one, two.slice(0, -1), two.slice(-1), three];
    const { saved, looked } = await told(NUMBER, pushed(NUMBER, 1), alone);
    expect({ saved, looked }).toEqual({ saved: [], looked: [] });
  });

  it("is not named before the session saved anything", async () => {
    const file = bothy(NUMBER);
    await runAo(["open", file], {});
    const looked = await runAo(["look", file], drawn(pushed(NUMBER, 1)));
    expect(looked.text).toContain("page 3 · ");
    expect(ofPage3(looked.text)).toEqual([]);
  });
});
