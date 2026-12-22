// A link to a place in the file leads nowhere once a save takes that place out: Word says nothing, a click does
// nothing. The save names each such link on its line, as it names a field, in a table's cells too, with what to write.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;
const place = (name: string, id: number, t: string): string =>
  para(`<w:bookmarkStart w:id="${id}" w:name="${name}"/>`, run(t), `<w:bookmarkEnd w:id="${id}"/>`);
const link = (name: string, t: string): string => `<w:hyperlink w:anchor="${name}">${run(t)}</w:hyperlink>`;
const field = (code: string, t: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(t)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const cell = (p: string): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p}</w:tc>`;
const table = (p: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(para(run("Slip")))}${cell(p)}</w:tr></w:tbl>`;

const TIDE = place("tide", 7, "High water is at noon.");
const EBB = place("ebb", 8, "Low water is at six.");

/** What a save says of the lines it left pointing at nothing, once `edit` is made to a file of these paragraphs. */
async function left(paras: string[], flags: string[], edit: (ls: string[]) => string[]): Promise<string[]> {
  const file = wordFile("Tides.docx", [TIDE, EBB, ...paras, para(run("Mind the rope."))].join(""));
  await runAo(["open", file], {});
  editBody(file, edit);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  const [, told = ""] = out.text.split("Left pointing at nothing by this save:\n");
  const lines = told.split("\n");
  return lines.slice(0, lines.findIndex((l) => !l.startsWith("- ")));
}
const without = (...words: string[]) => (ls: string[]): string[] => ls.filter((l) => !words.some((w) => l.includes(w)));

const TOLD =
  "its link to #tide leads nowhere, as this save took out what it names: write the #name of another place in the ( ), or the words alone.";

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as [string, string[]][])("a %s save that takes out a place", (_, flags) => {
  it.each([
    ["a link", para(run("See "), link("tide", "the tide"), run("."))],
    ["a link written as a field", para(run("See "), field('HYPERLINK \\l "tide"', "the tide"), run("."))],
    ["a link in a cell", table(para(link("tide", "the tide")))],
  ])("names %s to it", async (_kind, p) => {
    const told = await left([p], flags, without("High water"));
    expect(told).toEqual([expect.stringMatching(/^- body\.md line \d+: /u)]);
    expect(told[0]).toContain(TOLD);
  });

  it("names a field in a cell", async () => {
    const told = await left([table(para(field("REF tide \\h", "the tide")))], flags, without("High water"));
    expect(told).toEqual([expect.stringContaining("its ⟦field REF⟧ points at what this save took out")]);
  });

  it("does not say that a number changed where a field shows the words it took out", async () => {
    const file = wordFile("Tides.docx", [TIDE, para(run("As said: "), field("REF tide \\h", "High water is at noon."))].join(""));
    await runAo(["open", file], {});
    editBody(file, ([, ...rest]) => rest);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.text).toContain("its ⟦field REF⟧ points at what this save took out");
    expect(out.text).not.toContain("numbers changed");
  });

  it("names two links on a line together", async () => {
    const p = para(run("See "), link("tide", "the tide"), run(" and "), link("ebb", "the ebb"), run("."));
    expect(await left([p], flags, without("High water", "Low water"))).toEqual([
      expect.stringContaining("its links to #tide and #ebb lead nowhere, as this save took out what they name"),
    ]);
  });

  it("names no link that it takes out too, that led nowhere before, or that leads to the head of the file", async () => {
    const paras = [
      para(run("See "), link("tide", "the tide"), run(" now.")),
      para(run("Or "), link("moon", "the moon"), run(".")),
      para(run("Back "), link("_top", "up"), run(".")),
      para(run("And "), link("ebb", "the ebb"), run(".")),
    ];
    const told = await left(paras, flags, (ls) =>
      without("High water")(ls).map((l) => l.replace(/See .* now\./u, "See the chart now.")),
    );
    expect(told).toEqual([]);
  });
});
