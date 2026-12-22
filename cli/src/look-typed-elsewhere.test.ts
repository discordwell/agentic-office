// A look typed round words as Word's folder writes one, [words]{colour 808080}, on a slide's line or in a workbook's
// cell, which take none, is refused with where the look goes, so its signs never stand on the slide or in the cell;
// kept as signs, it is text. So is a look in a [ ] before a slide's words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const GREY = "{colour 808080}";

async function made(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], { PATH: "" })).exit).toBe(0);
  return file;
}

describe("a look typed on a slide", () => {
  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title: the gates",
    "content:",
    "  each gate is read twice",
    "table · x 0.92 y 5.20 w 6.00 h 1.00",
    "  | gate | turns |",
    "  | north | two a day |",
    "notes: say it slowly",
  ];
  const slides = async (...lines: string[]): Promise<{ file: string; text: string; exit: number }> => {
    const file = await made("the gates.pptx");
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
    return { file, ...(await ao("save", file)) };
  };

  it.each([
    ["a paragraph", /each gate/u, "each gate", `[each gate]${GREY}`],
    ["a cell", /two a day/u, "two a day", "two [a day]{colour accent1}"],
    ["the notes", /say it slowly/u, "slowly", `[slowly]${GREY}`],
  ])("is refused in %s", async (_, line, words, typed) => {
    const { file } = await slides(...SLIDE);
    const before = readFileSync(file);
    edit(file, 2, line, (l) => l.replace(words, typed));
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(1);
    expect(text).toContain("a slide's words take no look in { }");
    expect(readFileSync(file).equals(before)).toBe(true);
  });

  it("is refused on a new slide", async () => {
    const { exit, text } = await slides(...SLIDE.map((l) => l.replace("the gates", `[the gates]${GREY}`)));
    expect(exit).toBe(1);
    expect(text).toContain(`so ${GREY} would stand on the slide`);
  });

  it.each([
    ["[bold 40 pt]", ["write its words between `**…**`", "and `text 40 pt` on the line of its piece"]],
    ["[centered · size 14]", ["write `centered` and `text 14 pt` on the line of its piece"]],
  ])("is refused before a paragraph's words, with what sets it: %s", async (typed, ways) => {
    const { file } = await slides(...SLIDE);
    const before = readFileSync(file);
    edit(file, 2, /each gate/u, (l) => l.replace("each gate", `${typed} each gate`));
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(1);
    expect(text).toContain(`${typed} would stand on the slide`);
    for (const way of ways) expect(text).toContain(way);
    expect(readFileSync(file).equals(before)).toBe(true);
  });

  it.each(["[3] each gate", "[north gate] each gate", "\\[bold] each gate"])("is none in %s, which is text", async (typed) => {
    const { file } = await slides(...SLIDE);
    edit(file, 2, /each gate/u, (l) => l.replace("each gate", typed));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(await reread(file, 2)).toContain(`${typed.replace("\\", "")} is read twice`);
  });

  it("is text where its signs are kept, and stays text in a line edited", async () => {
    const { file } = await slides(...SLIDE);
    edit(file, 2, /each gate/u, (l) => l.replace("each gate", `each \\[gate]\\${GREY}`));
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 2, /read twice/u, (l) => l.replace("twice", "daily"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(await reread(file, 2)).toContain(`each [gate]${GREY} is read daily`);
  });
});

it("is refused in a workbook's cell, and text after a leading '", async () => {
  const file = await made("the gates.xlsx");
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8")}\nA1: [north]${GREY}\nA2: '[south]${GREY}\n`);
  const { exit, text } = await runAo(["save", file], { PATH: "" });
  expect(exit).toBe(1);
  expect(text).toContain("the cell's look on a line of format.md, as `A1: color 808080`");
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? partXml(opened.doc, "/xl/sharedStrings.xml") : undefined;
  const strings = read?.ok === true ? read.xml.text : "";
  expect(strings).not.toContain("[north]");
  expect(strings).toContain(`[south]${GREY}`);
  expect(readFileSync(sheet, "utf8")).toContain(`A2: '[south]${GREY}`);
});
