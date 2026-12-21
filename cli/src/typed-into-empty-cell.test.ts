// A word typed into a table cell that was empty takes the look of that cell's own paragraph mark, as Word draws it,
// never a look the file gives only to other cells' words: the table's line states a face only where its empty cells'
// marks have it too, and other cells' words that differ show it in a span.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const GREY = '<w:color w:val="808080"/>';
const run = (text: string, props = ""): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A cell of these runs, or an empty paragraph whose mark carries `mark`. */
const cell = (runs: string, mark = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p>${mark === "" ? "" : `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`}${runs}</w:p></w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const table = (rows: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="7800" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2600"/><w:gridCol w:w="2600"/><w:gridCol w:w="2600"/></w:tblGrid>${rows}</w:tbl><w:p/>`;

/** A form: plain bold heads, a grey prompt in each first cell, the figure cells empty with plain marks. */
const FORM = table(
  `${row(cell(run("Kestrow bells", "<w:b/>")), cell(run("sum", "<w:b/>")), cell(run("grant", "<w:b/>")))}${[1, 2, 3]
    .map(() => row(cell(run("name the bell part here", GREY)), cell(""), cell("")))
    .join("")}${row(cell(run("together", "<w:b/>")), cell(""), cell(""))}`,
);
/** The same form grey throughout: every run and every empty cell's mark. */
const GREY_FORM = table(
  `${row(cell(run("Kestrow bells", GREY)), cell(run("sum", GREY)), cell(run("grant", GREY)))}${row(
    cell(run("name the bell part here", GREY)),
    cell("", GREY),
    cell("", GREY),
  )}`,
);

/** The colour each run of these words has in the saved file's body, "none" for a run with no w:color. */
function colours(file: string, words: readonly string[]): string[] {
  const runs = [...mainXml(file).matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu)].map((m) => m[0]);
  return words.map((w) => {
    const r = runs.find((x) => x.includes(`>${w}</w:t>`));
    return r === undefined ? "missing" : (/<w:color w:val="(\w+)"/u.exec(r)?.[1] ?? "none");
  });
}

/** body.md's lines, anchors taken off. */
const lines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "body.md"), "utf8")
    .split("\n")
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

it("writes figures typed into empty cells in the cells' own look, not in the grey of the form's prompts", async () => {
  const file = wordFile("bells.docx", FORM);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const md = join(`${file}.ao`, "body.md");
  const text = readFileSync(md, "utf8");
  const figures = [
    ["210", "180"],
    ["95", "70"],
  ];
  let k = 0;
  const filled = text.replace(/\|  \|  \|$/gmu, (empty) => {
    const pair = figures[k++];
    return pair === undefined ? empty : `| ${pair[0]} | ${pair[1]} |`;
  });
  expect(k).toBeGreaterThan(2);
  writeFileSync(md, filled);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(colours(file, ["210", "180", "95", "70"])).toEqual(["none", "none", "none", "none"]);
  expect(mainXml(file)).not.toMatch(/<w:pStyle /u);
  expect(saved.text).not.toMatch(/made colour/u);
});

it("shows the prompts' grey on each prompt and none on the table's line, so words written over one are plain", async () => {
  const file = wordFile("bells.docx", FORM);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const opened = lines(file);
  expect(opened.find((l) => l.includes("⟦table"))).not.toContain("colour");
  expect(opened).toContain("| [name the bell part here]{colour 808080} |  |  |");
  expect(opened).toContain("| **Kestrow bells** | **sum** | **grant** |");
  const md = join(`${file}.ao`, "body.md");
  const text = readFileSync(md, "utf8");
  const filled = text.replace("| [name the bell part here]{colour 808080} |  |  |", "| Clapper | 210 | 180 |");
  expect(filled).not.toBe(text);
  writeFileSync(md, filled);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(colours(file, ["Clapper", "210", "180"])).toEqual(["none", "none", "none"]);
});

it("writes a word typed into an empty cell grey where the whole table, empty cells' marks too, is grey", async () => {
  const file = wordFile("bells.docx", GREY_FORM);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const opened = lines(file);
  expect(opened.find((l) => l.includes("⟦table"))).toContain("colour 808080");
  const md = join(`${file}.ao`, "body.md");
  const text = readFileSync(md, "utf8");
  const filled = text.replace("| name the bell part here |  |  |", "| Clapper | 210 | 180 |");
  expect(filled).not.toBe(text);
  writeFileSync(md, filled);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(colours(file, ["210", "180"])).toEqual(["808080", "808080"]);
});

const GEORGIA = '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="18"/>';
/** A form a tool wrote: every word's run carries Georgia 9 pt, the prompts grey too, the empty cells' marks nothing. */
const SET_FORM = table(
  `${row(cell(run("Kestrow bells", GEORGIA)), cell(run("sum", GEORGIA)), cell(run("grant", GEORGIA)))}${[1, 2]
    .map(() => row(cell(run("name the bell part here", `${GEORGIA}${GREY}`)), cell(""), cell("")))
    .join("")}${row(cell(run("together", GEORGIA)), cell(""), cell(""))}`,
);

it("sets figures typed into empty cells in the font and size the table's words share, never in the prompts' grey, and says so", async () => {
  const file = wordFile("bells.docx", SET_FORM);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const opened = lines(file);
  expect(opened.find((l) => l.includes("⟦table"))).toMatch(/Georgia 9 pt\] ⟦table/u);
  expect(opened.find((l) => l.includes("⟦table"))).not.toContain("colour");
  expect(opened).toContain("| [name the bell part here]{colour 808080} |  |  |");
  const md = join(`${file}.ao`, "body.md");
  const text = readFileSync(md, "utf8");
  const filled = text.replace("| [name the bell part here]{colour 808080} |  |  |", "| Clapper | 210 | 180 |");
  expect(filled).not.toBe(text);
  writeFileSync(md, filled);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain('"210" made Georgia, 9 pt, as the cells around it');
  expect(colours(file, ["Clapper", "210", "180"])).toEqual(["none", "none", "none"]);
  const runs = [...mainXml(file).matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu)].map((m) => m[0]);
  for (const figure of ["210", "180"]) {
    const r = runs.find((x) => x.includes(`>${figure}</w:t>`)) ?? "";
    expect(r).toContain('w:ascii="Georgia"');
    expect(r).toContain('<w:sz w:val="18"/>');
  }
});

it("sets a new row's figures under empty cells in the font and size the table's words share", async () => {
  const file = wordFile("bells.docx", SET_FORM);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const md = join(`${file}.ao`, "body.md");
  const had = readFileSync(md, "utf8").split("\n");
  const at = had.findIndex((l) => l.includes("| together |"));
  expect(at).toBeGreaterThan(0);
  writeFileSync(md, [...had.slice(0, at + 1), "| spare rope | 40 | 30 |", ...had.slice(at + 1)].join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const runs = [...mainXml(file).matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu)].map((m) => m[0]);
  for (const words of ["spare rope", "40", "30"]) {
    const r = runs.find((x) => x.includes(`>${words}</w:t>`)) ?? "";
    expect(r, words).toContain('w:ascii="Georgia"');
    expect(r, words).toContain('<w:sz w:val="18"/>');
  }
  expect(colours(file, ["spare rope", "40", "30"])).toEqual(["none", "none", "none"]);
});
