// The words of a text box show on its line, a paragraph in quotes each, wherever the box stands and in whichever form
// the file has it: DrawingML, VML, a group of shapes, in the body, a table's cell, a header. So do those of a block
// content control. A save that replaces a name in the text and leaves it in a box says which line still holds it.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { boxRun, groupRun, vmlBoxRun } from "./testing/text-boxes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, look = ""): string =>
  `<w:r>${look === "" ? "" : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs: readonly string[]): string => `<w:p>${runs.join("")}</w:p>`;
const PAGE = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple>';

const COVER = [para(run("Skelby ", "<w:b/>"), run("Boat Club")), para(run("Season guide 2041"))].join(
  "",
);
/** A made-up club's guide: a cover's text box, then lines that name the club. */
const guide = (box: string, more = ""): string =>
  wordFile(
    "Season guide.docx",
    [
      para(box),
      para(run("Skelby opens its slipway in April.")),
      more,
      para(run("Boats are kept ashore in winter.")),
    ].join(""),
  );

const unanchored = (l: string): string => l.replace(/^\{[0-9a-z]{6}\}\+? ?/u, "");
/** The body's line that starts so, less its anchor, once the file is opened. */
async function lineOf(file: string, starts: string): Promise<string | undefined> {
  const opened = await runAo(["open", file], {});
  expect(opened.exit, opened.text).toBe(0);
  return bodyLines(file).map(unanchored).find((l) => l.startsWith(starts));
}

describe("a text box's words", () => {
  it.each([
    ["a DrawingML box", boxRun(COVER), '"Skelby Boat Club" · "Season guide 2041"'],
    ["a VML box", vmlBoxRun(COVER), '"Skelby Boat Club" · "Season guide 2041"'],
    [
      "two boxes in a group",
      groupRun([para(run("Skelby Boat Club")), para(run("Members only"))]),
      '"Skelby Boat Club" · "Members only"',
    ],
    ["a field's stored result", boxRun(para(run("Page "), PAGE)), '"Page 3"'],
    [
      "words once a pending change is accepted",
      boxRun(
        para(
          run("Open "),
          `<w:del w:id="5" w:author="Ysmay Orde" w:date="2041-02-03T08:00:00Z"><w:r><w:delText>daily</w:delText></w:r></w:del>`,
          `<w:ins w:id="6" w:author="Ysmay Orde" w:date="2041-02-03T08:00:00Z">${run("weekly")}</w:ins>`,
        ),
      ),
      '"Open weekly"',
    ],
  ])("show on its line: %s", async (_, box, words) => {
    expect(await lineOf(guide(box), "⟦text box")).toBe(`⟦text box: ${words} · kept as is⟧`);
  });

  it("show in a table's cell, their brackets as [ ]", async () => {
    const cell = (x: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${x}</w:tc>`;
    const table = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(para(run("Slip")))}${cell(para(run("North"), boxRun(para(run("Berth 4 | ⟦kept⟧")))))}</w:tr></w:tbl>`;
    const line = await lineOf(guide(run("Cover"), table), "| Slip");
    expect(line?.replace(/\{[0-9a-z]{6}\} /u, "")).toBe(
      '| Slip | North ¶ ⟦text box: "Berth 4 | [kept]" · kept as is⟧ |',
    );
  });

  it("show in a header", async () => {
    const file = wordFile(
      "Season guide.docx",
      para(run("Boats are kept ashore in winter.")),
      para(run("Guide"), boxRun(para(run("Skelby Boat Club")))),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const lines = readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8").split("\n");
    expect(lines.map(unanchored)).toContain(
      '⟦text box: "Skelby Boat Club" · kept as is⟧',
    );
  });

  it("show for a block content control, as a cover page is one", async () => {
    const control = `<w:sdt><w:sdtPr><w:alias w:val="Cover"/><w:tag w:val="cover"/></w:sdtPr><w:sdtContent>${COVER}${para(boxRun(para(run("Printed in May"))))}</w:sdtContent></w:sdt>`;
    expect(await lineOf(guide(run("Welcome"), control), "⟦block content control")).toBe(
      '⟦block content control "cover": "Skelby Boat Club" · "Season guide 2041" · "Printed in May" · kept as is⟧',
    );
  });
});

describe("a save beside a text box", () => {
  /** Opens the file, writes `to` for `from` on the body's lines `on` takes, and saves. */
  async function renamed(file: string, on: (l: string) => boolean, flags: readonly string[]) {
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => (on(l) ? l.replace("Skelby", "Dunmarrow") : l)));
    return runAo(["save", file, ...flags], {});
  }

  it.each([[[]], [["--track", "--author", "Ysmay Orde"]]])(
    "that replaces a name says the box still holds it: %s",
    async (flags) => {
      const file = guide(boxRun(COVER));
      const saved = await renamed(file, (l) => !l.includes("⟦text box"), flags);
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain(
        '"Skelby", which this save replaced in body.md line 2, still stands in the text box on body.md line 1',
      );
      expect(bodyLines(file).some((l) => l.includes('"Skelby Boat Club"'))).toBe(true);
    },
  );

  it("that changes other words says nothing of it", async () => {
    const file = guide(boxRun(COVER));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("in winter", "from October")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).not.toContain("still stands");
    expect(bodyLines(file).map(unanchored)[0]).toBe(
      '⟦text box: "Skelby Boat Club" · "Season guide 2041" · kept as is⟧',
    );
  });

  it("refuses new words in a box that holds a field, naming whose words they are", async () => {
    const file = guide(boxRun(para(run("Skelby, page "), PAGE)));
    const was = mainXml(file);
    const saved = await renamed(file, (l) => l.includes("⟦text box"), []);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain('⟦text box: "Skelby, page 3" · kept as is⟧');
    expect(saved.text).toContain("The words in its quotes are the object's own");
    expect(mainXml(file)).toBe(was);
  });
});
