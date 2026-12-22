// A table whose lines are cut and put past a paragraph the save keeps where it is, one with a note, goes there itself:
// its merged cells, looks, comments and notes go along, where it was made again as a plain new table. Tracked, a copy
// goes in and the table is struck where it stood, so Reject All gives the file back.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { flowOf } from "./testing/flow.ts";
import { SAVES } from "./testing/lists.ts";
import { mainXml, withComments, wordFileWithNotes } from "./testing/word.ts";
import { decided, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const cell = (paragraphs: string, props = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${props}</w:tcPr>${paragraphs}</w:tc>`;
const words = (t: string, props = ""): string => cell(par(run(t)), props);
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const grid = (n: number): string => `<w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(n)}</w:tblGrid>`;
const table = (n: number, ...rows: string[]): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblCaption w:val="Store list"/></w:tblPr>' +
  `${grid(n)}${rows.join("")}</w:tbl>`;
const note = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const NAIL =
  `<w:commentRangeStart w:id="7"/>${run("Nail")}<w:commentRangeEnd w:id="7"/>` +
  '<w:r><w:commentReference w:id="7"/></w:r>';
const CONTROL =
  '<w:sdt><w:sdtPr><w:alias w:val="Size"/><w:tag w:val="size"/><w:id w:val="4711"/><w:text/></w:sdtPr>' +
  `<w:sdtContent>${run("Long")}</w:sdtContent></w:sdt>`;
const HEAD = row(words("Item"), words("Size"), words("Cost"));
const ROPE = row(words("Rope"), words("Long"), words("4"));

/** Each table by what it holds that a new table loses, and its words. */
const LOOKS = {
  "cells merged across": [
    table(3, row(words("Item and size", '<w:gridSpan w:val="2"/>'), words("Cost")), ROPE),
    "[Item and size | Cost / Rope | Long | 4]",
  ],
  "cells merged down": [
    table(
      3,
      HEAD,
      row(words("Rope", '<w:vMerge w:val="restart"/>'), words("Long"), words("4")),
      row(cell(par(), "<w:vMerge/>"), words("Short"), words("2")),
    ),
    "[Item | Size | Cost / Rope | Long | 4 /  | Short | 2]",
  ],
  "words and cells of their own look": [
    table(
      3,
      HEAD,
      row(
        cell(`<w:p><w:pPr><w:jc w:val="right"/></w:pPr>${run("Rope", '<w:rPr><w:color w:val="C00000"/></w:rPr>')}</w:p>`),
        words("Long", '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>'),
        words("4", '<w:vAlign w:val="bottom"/>'),
      ),
    ),
    "[Item | Size | Cost / Rope | Long | 4]",
  ],
  "a table in a cell": [
    table(
      3,
      HEAD,
      row(
        words("Rope"),
        cell(table(2, row(words("In"), words("Out"))) + par(run("Long"))),
        words("4"),
      ),
    ),
    "[Item | Size | Cost / Rope | [In | Out]¶Long | 4]",
  ],
} as const;
const HOLDS = {
  "a comment": table(3, HEAD, row(cell(par(NAIL)), words("Long"), words("4"))),
  "a note": table(3, HEAD, row(cell(par(run("Rope"), note(2))), words("Long"), words("4"))),
  "a control": table(3, HEAD, row(words("Rope"), cell(par(CONTROL)), words("4"))),
} as const;

const tablesOf = (xml: string): string => /<w:tbl>.*<\/w:tbl>/su.exec(xml)?.[0] ?? "";
const isTable = (l: string): boolean => /⟦table ·|^\{\w+\} +\||^\|/u.test(l);

/** The table's lines cut from the body and put right under the line that holds `under`; "" the file's start. */
const movedUnder =
  (under: string) =>
  (lines: string[]): string[] => {
    const cut = lines.filter(isTable);
    const rest = lines.filter((l) => !isTable(l));
    const at = under === "" ? 0 : rest.findIndex((l) => l.includes(under)) + 1;
    return rest.toSpliced(at, 0, ...cut);
  };

async function store(blocks: string): Promise<string> {
  const file = wordFileWithNotes("Store list.docx", blocks, ["Asked in May.", "Of hemp."]);
  const asked = par(run("Which nail?"));
  withComments(file, `<w:comment w:id="7" ${HERS} w:initials="IT">${asked}</w:comment>`);
  await runAo(["open", file], {});
  return file;
}
const FIRST = par(run("Store list"));
const NOTED = par(run("Kept by the clerk"), note(1), run("."));
const LAST = par(run("Counted weekly.")) + par(run("Shut on Sunday."));
const ENDS =
  '<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr></w:pPr>' +
  `${run("Open all week.")}</w:p>`;

describe.each(SAVES)("a table moved past a paragraph with a note, saved $how", ({ how, flags }) => {
  it.each(Object.entries(LOOKS))("goes there with %s", async (_, [xml, shown]) => {
    const file = await store(FIRST + xml + NOTED + LAST);
    const was = tablesOf(mainXml(file));
    editBody(file, movedUnder("Counted weekly."));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const now = decided(file, "accept");
    const below = ["Kept by the clerk.", "Counted weekly.", shown, "Shut on Sunday."];
    expect(flowOf(now)).toEqual(["Store list", ...below]);
    expect(tablesOf(now)).toBe(was);
    expect(out.text).toContain("body.md line 4: moved the table here from line 2");
    expect(out.text).not.toContain("saved as a new table");
    if (how === "tracked") {
      expect(out.text).toContain("an insertion here and a deletion there");
      const back = decided(file, "reject");
      expect(tablesOf(back)).toBe(was);
      expect(flowOf(back)[1]).toBe(shown);
    }
  });

  it("goes to the file's first line, with a word of it changed and a row added", async () => {
    const [xml] = LOOKS["cells merged across"];
    const file = await store(FIRST + NOTED + par(run("Counted weekly.")) + xml + par(run("End.")));
    editBody(file, (lines) => {
      const next = movedUnder("")(lines).map((l) => l.replace("| Long |", "| Thick |"));
      return next.toSpliced(3, 0, "| Tape | Wide | 7 |");
    });
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const now = decided(file, "accept");
    expect(flowOf(now)).toEqual([
      "[Item and size | Cost / Rope | Thick | 4 / Tape | Wide | 7]",
      "Store list",
      "Kept by the clerk.",
      "Counted weekly.",
      "End.",
    ]);
    expect(now).toContain('<w:gridSpan w:val="2"/>');
    if (how === "tracked") expect(tablesOf(decided(file, "reject"))).toBe(xml);
  });

  it("goes in between a paragraph's words and the section break it holds", async () => {
    const [xml, shown] = LOOKS["cells merged across"];
    const file = await store(FIRST + xml + NOTED + ENDS + LAST);
    const was = mainXml(file);
    editBody(file, movedUnder("Open all week."));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const [before = "", after = ""] = decided(file, "accept").split('w:orient="landscape"');
    expect(before.indexOf("Open all week.")).toBeLessThan(before.indexOf('<w:gridSpan w:val="2"/>'));
    expect(after).not.toContain("<w:tbl>");
    expect(flowOf(decided(file, "accept"))).toEqual([
      "Store list",
      "Kept by the clerk.",
      "Open all week.",
      shown,
      "",
      "Counted weekly.",
      "Shut on Sunday.",
    ]);
    if (how === "tracked") {
      const back = decided(file, "reject");
      expect(flowOf(back)).toEqual(flowOf(was));
      expect(back).toMatch(/landscape"\/><\/w:sectPr><\/w:pPr>(?:(?!<w:p[ >]).)*Open all week\./u);
    }
  });

  it("goes in between a line moved with it and another table", async () => {
    const [across, shown] = LOOKS["cells merged across"];
    const [down, other] = LOOKS["cells merged down"];
    const file = await store(across + FIRST + NOTED + down + LAST);
    editBody(file, (lines) => {
      const cut = lines.slice(0, 3);
      const weekly = lines.filter((l) => l.includes("Counted weekly."));
      const rest = lines.slice(3).filter((l) => !weekly.includes(l));
      const at = rest.findIndex((l) => l.includes("Kept by the clerk")) + 1;
      return rest.toSpliced(at, 0, ...weekly, ...cut);
    });
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(flowOf(decided(file, "accept"))).toEqual([
      "Store list",
      "Kept by the clerk.",
      "Counted weekly.",
      shown,
      "",
      other,
      "Shut on Sunday.",
    ]);
    if (how === "tracked")
      expect(flowOf(decided(file, "reject"))).toEqual([
        shown,
        "Store list",
        "Kept by the clerk.",
        other,
        "Counted weekly.",
        "Shut on Sunday.",
      ]);
  });
});

it.each(Object.entries(HOLDS))("moved directly it takes along %s in a cell", async (_, xml) => {
  const file = await store(FIRST + xml + NOTED + LAST);
  editBody(file, movedUnder("Counted weekly."));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  const now = mainXml(file);
  expect(tablesOf(now)).toBe(xml);
  expect(flowOf(now).findIndex((b) => b.startsWith("["))).toBe(3);
});

it.each([
  ["a note", "[^1]"],
  ["a control", '⟦control "Long"⟧'],
] as const)("tracked, one with %s in a cell stays, and the save says why", async (kind, holds) => {
  const file = await store(FIRST + HOLDS[kind] + NOTED + LAST);
  editBody(file, movedUnder("Counted weekly."));
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit).toBe(1);
  expect(out.text).toContain(`no copy can hold its ${holds}: put its lines back after line 1`);
  expect(out.text).toContain("save the move in a save without --track");
  expect(out.text.match(/was moved/gu)).toHaveLength(1);
  expect(tablesOf(mainXml(file))).toBe(HOLDS[kind]);
  expect(flowOf(mainXml(file))[1]).toMatch(/^\[Item/u);
  expect(bodyLines(file).filter(isTable)).toHaveLength(3);
});
