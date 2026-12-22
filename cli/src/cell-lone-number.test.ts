// A number typed alone in a table's cell, as "2. Deliveries", is the cell's words, in a cell the file has, a new row
// and a new table alike, where a new row's or table's became an item of a list; and a number typed with a backslash
// before its sign, "2\. Deliveries", is words without the backslash, in a cell and on a line.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { para } from "./testing/lists.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (s: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(s)}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${row("part", "asked by")}${row("none yet", "the baker")}</w:tbl>`;

/** The file's body.md edited and saved: each paragraph's words in the file, "- " before those of a list's item. */
async function saved(edit: (body: string) => string, ...flags: string[]): Promise<string[]> {
  const file = wordFile("the parts.docx", `${para("the lines")}${TABLE}${para("the end")}`);
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  editBody(file, (ls) => edit(ls.join("\n")).split("\n"));
  const { exit, text } = await runAo(["save", file, ...flags], {});
  expect(exit, text).toBe(0);
  // What the folder shows is what the file holds: a second save finds nothing to do.
  expect((await runAo(["save", file], {})).text).toContain("Nothing to save");
  expect(bodyLines(file).join("\n")).not.toContain("\\");
  return [...mainXml(file).matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map(([p]) => {
    const words = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
    return `${p.includes("<w:numPr>") ? "- " : ""}${words}`;
  });
}

const after = (line: string, more: string) => (body: string): string =>
  body.replace(new RegExp(`^(.*${line}.*)$`, "mu"), (l) => `${l}\n${more}`);

describe("a number alone in its cell", () => {
  it.each([
    ["the file has", (b: string) => b.replace("none yet", "2. Deliveries")],
    ["of a new row", after("the baker", "| 2. Deliveries | the driver |")],
    ["of a new table", after("the end", "⟦table⟧\n| 1. Ovens | 2 |\n| 2. Deliveries | 3 |")],
  ])("is words in a cell %s", async (_, edit) => {
    expect(await saved(edit)).toContain("2. Deliveries");
  });

  it("is words in a tracked new row", async () => {
    expect(await saved(after("the baker", "| 2. Deliveries | x |"), "--track")).toContain(
      "2. Deliveries",
    );
  });

  it("is words beside a paragraph with none", async () => {
    const words = await saved(after("the baker", "| steps ¶ 1. packing | x |"));
    expect(words).toContain("1. packing");
  });

  it("is an item where the line writes one, and numbers on each of a cell's paragraphs are a list", async () => {
    const words = await saved(
      after("the baker", "| - 1. packing | x |\n| 1. load ¶ 2. drive | y |"),
    );
    expect(words).toEqual(expect.arrayContaining(["- packing", "- load", "- drive"]));
  });
});

describe("a number typed with a backslash before its sign", () => {
  it("is words in a cell, one or several", async () => {
    const words = await saved((b) =>
      b.replace("none yet", "1\\. load ¶ 2\\) drive").replace("the baker", "**3\\. rest**"),
    );
    expect(words).toEqual(expect.arrayContaining(["1. load", "2) drive", "3. rest"]));
  });

  it("is words on a new line and on one the file has", async () => {
    const words = await saved((b) =>
      after("the end", "3\\. closing\na\\) more")(b.replace("the lines", "2\\. the lines")),
    );
    expect(words).toEqual(expect.arrayContaining(["2. the lines", "3. closing", "a) more"]));
  });

  it("keeps a backslash of the text's own", async () => {
    const file = wordFile("the parts.docx", para("2\\. the lines"));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(bodyLines(file)[0]).toContain("2\\\\. the lines");
    editBody(file, (ls) => ls.map((l) => l.replace("lines", "words")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file)).toContain("2\\. the words");
  });
});
