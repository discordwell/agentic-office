// Words changed in the quotes of a text box's line are changed in the box, in the body, a table's cell or a header, in
// each form the file holds the box in, the paragraph's runs keeping their look; tracked, each change stands on its ↳
// line and is accepted or rejected there. A paragraph of the box that holds more than text keeps its words, and the
// quotes neither add a paragraph nor take one out.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { boxRun, groupRun, twoFormBoxRun, vmlBoxRun } from "./testing/text-boxes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, look = ""): string =>
  `<w:r>${look === "" ? "" : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs: readonly string[]): string => `<w:p>${runs.join("")}</w:p>`;
const PAGE = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple>';
const COVER = [para(run("Skelby ", "<w:b/>"), run("Boat Club")), para(run("Season guide 2041"))].join("");
const LINE = '⟦text box: "Skelby Boat Club" · "Season guide 2041"⟧';

const guide = (...blocks: readonly string[]): string =>
  wordFile("Season guide.docx", [...blocks, para(run("Boats are kept ashore in winter."))].join(""));
const unanchored = (l: string): string => l.replace(/^\{[0-9a-z]{6}\}\+? ?/u, "");
const lines = (file: string): string[] => bodyLines(file).map(unanchored).filter((l) => l !== "");
/** The words and look of each run in the file's text boxes, a list for each box. */
const boxes = (xml: string): string[][] =>
  [...xml.matchAll(/<w:txbxContent>(.*?)<\/w:txbxContent>/gu)].map((m) =>
    [...(m[1] ?? "").matchAll(/<w:r>(<w:rPr>.*?<\/w:rPr>)?<w:(?:t|delText)[^>]*>([^<]*)</gu)].map(
      (r) => `${r[1] === undefined ? "" : "bold "}${r[2] ?? ""}`,
    ),
  );

async function saved(file: string, from: string, to: string, ...flags: readonly string[]) {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(from, to)));
  return runAo(["save", file, ...flags], {});
}

describe("a text box's words changed in its quotes", () => {
  const NEW = [["bold Dunmarrow ", "Boat Club", "Season guide 2041"]];

  it.each([
    ["DrawingML", boxRun(COVER), NEW],
    ["VML", vmlBoxRun(COVER), NEW],
    ["both forms", twoFormBoxRun(COVER, COVER), [...NEW, ...NEW]],
    ["a group", groupRun([para(run("Members only")), COVER]), [["Members only"], ...NEW]],
  ])("are changed in the box, each run in its look: %s", async (_, box, now) => {
    const file = guide(para(box));
    const said = await saved(file, "Skelby", "Dunmarrow");
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain('"Skelby Boat Club" now "Dunmarrow Boat Club"');
    expect(boxes(mainXml(file))).toEqual(now);
    expect(mainXml(file)).not.toMatch(/<w:(?:ins|del) |Skelby/u);
    expect(lines(file)[0]).toContain('"Dunmarrow Boat Club" · "Season guide 2041"⟧');
  });

  it("show on a line a save takes, with a word of the guide that says so", async () => {
    const file = guide(para(boxRun(COVER)));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lines(file)[0]).toBe(LINE);
    expect(readFileSync(join(`${file}.ao`, "README.md"), "utf8")).toContain("change the words there");
  });

  it.each([
    ["accept", "Dunmarrow"],
    ["reject", "Skelby"],
  ])("are tracked in both forms, and one word on each ↳ line settles both: %s", async (word, name) => {
    const file = guide(para(twoFormBoxRun(COVER, COVER)));
    const said = await saved(file, "Skelby", "Dunmarrow", "--track", "--author", "Wrenna Orde", "--close");
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain("The saved file holds 2 tracked changes (1 insertion, 1 deletion");
    const xml = mainXml(file);
    expect(xml.match(/<w:del [^>]*w:author="Wrenna Orde"/gu)).toHaveLength(2);
    expect(xml.match(/<w:ins [^>]*w:author="Wrenna Orde"/gu)).toHaveLength(2);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lines(file).slice(1, 3).map((l) => l.replace(/, \d{4}-\d\d-\d\d/u, ""))).toEqual([
      '  ↳ pending deletion by Wrenna Orde: "Skelby"',
      '  ↳ pending insertion by Wrenna Orde: "Dunmarrow"',
    ]);
    const back = await saved(file, "↳ pending", `↳ ${word}`);
    expect(back.exit, back.text).toBe(0);
    const left = boxes(mainXml(file)).map((b) => b.join("").replaceAll("bold ", ""));
    expect(left).toEqual(Array(2).fill(`${name} Boat ClubSeason guide 2041`));
    expect(mainXml(file)).not.toContain("Wrenna Orde");
  });

  it("are changed in a table's cell and in a header that holds the box alone", async () => {
    const cell = (x: string): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${x}</w:tc>`;
    const table = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(para(run("Slip")))}${cell(para(run("North"), boxRun(para(run("Berth 4")))))}</w:tr></w:tbl>`;
    const file = wordFile(
      "Season guide.docx",
      [table, para(run("Boats are kept ashore in winter."))].join(""),
      para(boxRun(COVER)),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const head = join(`${file}.ao`, "header-footer.md");
    writeFileSync(head, readFileSync(head, "utf8").replace("Skelby", "Dunmarrow"));
    const said = await saved(file, "Berth 4", "Berth 5");
    expect(said.exit, said.text).toBe(0);
    expect(boxes(mainXml(file))).toEqual([["Berth 5"]]);
    expect(boxes(mainXml(file, "/word/header1.xml"))).toEqual(NEW);
  });

  it("are tracked in a header that holds the box alone, and settled there", async () => {
    const file = wordFile(
      "Season guide.docx",
      para(run("Boats are kept ashore in winter.")),
      para(boxRun(COVER)),
    );
    const header = async (from: string, to: string, ...flags: readonly string[]) => {
      expect((await runAo(["open", file], {})).exit).toBe(0);
      const head = join(`${file}.ao`, "header-footer.md");
      writeFileSync(head, readFileSync(head, "utf8").replaceAll(from, to));
      return runAo(["save", file, ...flags], {});
    };
    const said = await header("Skelby", "Dunmarrow", "--track", "--author", "Wrenna Orde", "--close");
    expect(said.exit, said.text).toBe(0);
    expect(mainXml(file, "/word/header1.xml")).toContain("<w:delText");
    const settled = await header("↳ pending", "↳ accept");
    expect(settled.exit, settled.text).toBe(0);
    expect(mainXml(file, "/word/header1.xml")).not.toMatch(/Skelby|Wrenna Orde/u);
    expect(mainXml(file, "/word/header1.xml")).toContain("Dunmarrow");
  });

  it("are the ones a receipt shows beside a decision, not the paragraph the box hangs on", async () => {
    const file = guide(para(run("Moorings"), boxRun(COVER)));
    expect((await saved(file, "Skelby", "Dunmarrow", "--track", "--author", "Wrenna Orde", "--close")).exit).toBe(0);
    const settled = await saved(file, "↳ pending", "↳ reject");
    expect(settled.exit, settled.text).toBe(0);
    expect(settled.text).toMatch(/line 3: rejected .* now: .*"Skelby Boat Club"/u);
    expect(settled.text).not.toMatch(/now: .*Moorings/u);
  });

  it("leave a paragraph empty where its quotes are", async () => {
    const file = guide(para(boxRun(COVER)));
    const said = await saved(file, ' · "Season guide 2041"', ' · ""');
    expect(said.exit, said.text).toBe(0);
    expect(boxes(mainXml(file))).toEqual([["bold Skelby ", "Boat Club"]]);
    expect(lines(file)[0]).toBe('⟦text box: "Skelby Boat Club"⟧');
  });

  it("are named by the receipt where a name replaced elsewhere still stands there, as words a save changes", async () => {
    const file = guide(para(boxRun(COVER)), para(run("Skelby opens its slipway in April.")));
    const said = await saved(file, "Skelby opens", "Dunmarrow opens");
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain(
      'still stands in the text box on body.md line 1: change it in the quotes there and save, unless it is to stay.',
    );
  });
});

describe("a text box's line a save cannot write", () => {
  const LINK = '<w:hyperlink w:anchor="top"><w:r><w:t>the club</w:t></w:r></w:hyperlink>';
  const PENDING = `<w:ins w:id="7" w:author="Tansy" w:date="2041-02-03T08:00:00Z">${run("Skelby")}</w:ins>`;

  it.each([
    ["words beside a field", para(run("Skelby, page "), PAGE), "Skelby", "Dunmarrow", "stands there with a field"],
    ["words beside a link", para(run("Skelby, "), LINK), "Skelby", "Dunmarrow", "stands there with a field, a link"],
    ["a paragraph more", COVER, ' · "Season', ' · "Issue 1" · "Season', "adds none and takes none out"],
    ["a look typed", COVER, "Season guide", "**Season** guide", "would be printed"],
    ["a person's pending words", para(PENDING, run(" Boat Club")), "Skelby", "Dunmarrow", "Tansy"],
  ])("is refused, and the file stays as it was: %s", async (_, inner, from, to, why) => {
    const file = guide(para(boxRun(inner + para(run("Slipway plan")))));
    const was = mainXml(file);
    const said = await saved(file, from, to);
    expect(said.exit, said.text).toBe(1);
    expect(said.text).toContain(why);
    expect(mainXml(file)).toBe(was);
  });
});
