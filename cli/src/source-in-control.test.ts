// Word's References puts a source's field in a content control, "⟦control "⟦field CITATION: …⟧"⟧" in the folder: one
// token, whole. A line that holds one takes an edit beside it, and the source goes with its sentence to another line.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { fld, run } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const field = (instr: string, shown: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>${fld("separate")}${run(shown)}${fld("end")}`;
const control = (id: number, props: string, inner: string): string =>
  `<w:sdt><w:sdtPr>${props}<w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
const source = control(771, "<w:citation/>", field("CITATION Mar24 \\l 2057", "(Marrack, 2024)"));
const within = control(773, '<w:tag w:val="crew"/>', `${run("The ")}${control(774, '<w:tag w:val="page"/>', field("PAGE", "3") + run(" crew"))}`);
const SOURCE = '⟦control "⟦field CITATION: "(Marrack, 2024)"⟧"⟧';

const opened = async (body: string, mode: readonly string[]): Promise<string> => {
  const file = wordFile("Loft rules.docx", body);
  expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
  return file;
};
const saved = async (file: string, edit: (lines: string[]) => string[]): Promise<string> => {
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return mainXml(file);
};

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as const)("a source of Word's References, %s", (_, mode) => {
  it.each([
    ["a source", source],
    ["a control with another in it", within],
  ])("a line that holds %s takes an edit beside it", async (_, held) => {
    const file = await opened(`<w:p>${run("The loft was built in 1904 ")}${held}${run(" and is swept.")}</w:p>`, mode);
    const xml = await saved(file, (lines) => lines.map((l) => l.replace("is swept", "is tarred")));
    expect(xml).toContain("tarred");
    expect(xml).toContain(held);
  });

  it("goes with its words to another line, in a control of its own", async () => {
    const file = await opened(`<w:p>${run("The loft was built in 1904 ")}${source}${run(".")}</w:p><w:p>${run("The beam is oak.")}</w:p>`, mode);
    expect(bodyLines(file)[0]).toContain(SOURCE);
    const xml = await saved(file, (lines) => lines.map((l) => l.replace(` ${SOURCE}`, "").replace("oak.", `oak ${SOURCE}.`)));
    const beam = xml.slice(xml.indexOf("The beam"));
    expect(beam).toContain("<w:citation/>");
    expect(beam).toContain(" CITATION Mar24 \\l 2057 ");
    expect(beam).not.toContain('<w:id w:val="771"/>');
    expect(xml.includes('<w:id w:val="771"/>')).toBe(mode.length > 0);
  });
});
