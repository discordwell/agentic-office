// A letterhead made as a table: the words of its cells are edited in header-footer.md as those of a table of the body
// are, each change on its own words, direct and tracked.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string, look = ""): string =>
  `<w:r>${look === "" ? "" : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (runs: string): string => `<w:p>${runs}</w:p>`;
const cell = (blocks: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${blocks}</w:tc>`;
const WIDE = "<w:caps/>";
/** A header of one row, "Kestrel Lane" and an office of two paragraphs, over a line of its own. */
const HEADER = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(para(`${run("Kestrel", WIDE)}${run(" Lane")}`))}${cell(`${para(run("Wharf office"))}${para(run("Open at nine"))}`)}</w:tr></w:tbl>${para(run("Page head"))}`;

const PART = "/word/header1.xml";
const lines = (file: string): string => join(`${file}.ao`, "header-footer.md");
/** The header's text runs in order, each with its w:ins or w:del, as "+words", "-words" or "words". */
const runs = (file: string): string[] =>
  [
    ...mainXml(file, PART).matchAll(
      /<w:(ins|del) [^>]*>\s*(?:<w:r[ >][\s\S]*?<\/w:r>)+\s*<\/w:\1>|<w:r[ >][\s\S]*?<\/w:r>/gu,
    ),
  ].map(
    (m) =>
      `${m[1] === "ins" ? "+" : m[1] === "del" ? "-" : ""}${[...m[0].matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</gu)].map((x) => x[1]).join("")}`,
  );

async function saved(edit: (text: string) => string, tracked: boolean): Promise<string> {
  const file = wordFile("Letterhead.docx", para(run("Dear Ilvara,")), HEADER);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const was = readFileSync(lines(file), "utf8");
  const now = edit(was);
  expect(now).not.toBe(was);
  writeFileSync(lines(file), now);
  const out = await runAo(["save", file, ...(tracked ? ["--track"] : [])], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}

describe("the words of a header's table", () => {
  it("one word replaced keeps the look of the word it replaces, and every other cell", async () => {
    const file = await saved((t) => t.replace("Kestrel", "Merlin"), false);
    expect(runs(file).join("|")).toBe("Merlin| Lane|Wharf office|Open at nine|Page head");
    expect(mainXml(file, PART)).toMatch(/<w:rPr><w:caps\/><\/w:rPr><w:t[^>]*>Merlin</u);
  });

  it("one word replaced is tracked on that word alone", async () => {
    const file = await saved((t) => t.replace("Wharf office", "Wharf house"), true);
    const now = runs(file);
    expect(now.filter((r) => /^[-+]/u.test(r)).sort()).toEqual(["+house", "-office"]);
    expect(now).toContain("Open at nine");
  });

  it("all the words of a cell and a word of its second paragraph change in one save", async () => {
    const file = await saved(
      (t) => t.replace("Kestrel Lane", "Thimble Row").replace("Open at nine", "Open at ten"),
      false,
    );
    expect(runs(file).join("|").replace(/\|(?=ten| )/gu, "")).toBe(
      "Thimble Row|Wharf office|Open at ten|Page head",
    );
  });

  it("a word made bold is bold alone", async () => {
    const file = await saved((t) => t.replace("Wharf office", "**Wharf** office"), false);
    expect(mainXml(file, PART)).toMatch(/<w:b\/>[\s\S]*?<w:t[^>]*>Wharf</u);
    expect(runs(file).join("")).toBe("Kestrel LaneWharf officeOpen at ninePage head");
  });
});
