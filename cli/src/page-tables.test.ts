// A page's size or margins changed in a save: each table of the section no wider than its old text keeps its share of
// the new text's width, so a table that filled an A4 page's text fills a Letter page's, one in a content control too;
// a table set wider than the text, as one put on a landscape page to fit, and one Word sizes to its words keep their
// widths. The receipt counts and names each table it widened, and only those.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** wordFile's A4 page, 11,906 twips wide, with 1,440 twips margins each side. */
const A4_TEXT = 11906 - 2 * 1440;
/** A Letter page's text with the same margins. */
const LETTER_TEXT = 12240 - 2 * 1440;

const cell = (w: number, text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
/** A table of two rows over these grid columns, as Word writes a fixed one. */
function table(grid: readonly number[]): string {
  const total = grid.reduce((a, b) => a + b, 0);
  const row = (label: string): string =>
    `<w:tr>${grid.map((w, k) => cell(w, `${label} ${k + 1}`)).join("")}</w:tr>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${grid
    .map((w) => `<w:gridCol w:w="${w}"/>`)
    .join("")}</w:tblGrid>${row("Head")}${row("Cell")}</w:tbl><w:p/>`;
}
const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

const FULL = [3000, 3026, 3000];
const HALF = [2256, 2257];
const WIDE = [4000, 4000, 4000];
const BODY = [
  para("The kit"),
  table(FULL),
  para("Notes"),
  table(HALF),
  para("Plan"),
  table(WIDE),
].join("");

const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

/** Each table of the main part: its grid, its w:tblW and each row's cells' w:tcW, in twips. */
function tablesOf(file: string): { grid: number[]; tblW: number; rows: number[][] }[] {
  const nums = (xml: string, re: RegExp): number[] =>
    [...xml.matchAll(re)].map((m) => Number(m[1]));
  return mainXml(file)
    .split("</w:tbl>")
    .slice(0, -1)
    .map((t) => {
      const own = t.slice(t.lastIndexOf("<w:tbl>"));
      return {
        grid: nums(
          own.replace(/<w:tblGridChange\b[\s\S]*?<\/w:tblGridChange>/gu, ""),
          /<w:gridCol w:w="(\d+)"/gu,
        ),
        tblW:
          nums(
            own.replace(/<w:tblPrChange[\s\S]*?<\/w:tblPrChange>/gu, ""),
            /<w:tblW w:w="(\d+)"/gu,
          )[0] ?? 0,
        rows: own
          .split("</w:tr>")
          .slice(0, -1)
          .map((r) =>
            nums(r.replace(/<w:tcPrChange[\s\S]*?<\/w:tcPrChange>/gu, ""), /<w:tcW w:w="(\d+)"/gu),
          ),
      };
    });
}

/** The body's end line set to Letter, the page's other words as they were. */
const toLetter = (lines: string[]): string[] =>
  lines.map((l) => (l.includes("⟦end of the document⟧") ? l.replace("A4", "Letter") : l));

it.each([[[]], [["--track"]]])(
  "an A4 page made Letter keeps each table's share of the text's width (%j)",
  async (flags) => {
    const file = wordFile("Guide.docx", BODY);
    await runAo(["open", file], {});
    editBody(file, toLetter);
    const saved = await runAo(["save", file, ...flags], {});
    expect(saved.exit).toBe(0);
    const [full, half, wide] = tablesOf(file);
    // The full table fills the Letter text; the half one keeps its half; each row of cells is as wide as its grid.
    expect(sum(full?.grid ?? [])).toBe(LETTER_TEXT);
    expect(Math.abs(sum(half?.grid ?? []) / LETTER_TEXT - sum(HALF) / A4_TEXT)).toBeLessThan(
      1 / LETTER_TEXT,
    );
    for (const t of [full, half]) {
      expect(t?.tblW).toBe(sum(t?.grid ?? []));
      for (const r of t?.rows ?? []) expect(sum(r)).toBe(sum(t?.grid ?? []));
    }
    // The table set wider than the A4 text keeps its widths.
    expect(wide?.grid).toEqual(WIDE);
    // The folder's line for the full table shows its new widths, each to the point: they come to the Letter text.
    const shown = bodyLines(file)
      .find((l) => l.includes("⟦table"))
      ?.match(/widths ([\d., pt]+)\]/u)?.[1]
      ?.split(", ")
      .map((w) => Number.parseFloat(w));
    expect(Math.abs(sum(shown ?? []) - LETTER_TEXT / 20)).toBeLessThanOrEqual(shown?.length ?? 0);
  },
);

it.each([[[]], [["--track"]]])(
  "the receipt counts and names each table a page change widens, and no other (%j)",
  async (flags) => {
    const file = wordFile("Guide.docx", BODY);
    await runAo(["open", file], {});
    const tables = bodyLines(file).flatMap((l, k) => (l.includes("⟦table") ? [k + 1] : []));
    editBody(file, toLetter);
    const saved = await runAo(["save", file, ...flags], {});
    expect(saved.exit).toBe(0);
    // The page's setup, and the two tables no wider than the A4 text; the wider one is as it was.
    expect(saved.text).toContain("Saved Guide.docx: 3 changes,");
    const [full, half, wide] = tables;
    for (const at of [full, half])
      expect(saved.text).toMatch(new RegExp(`body\\.md line ${at}: the table widened`, "u"));
    expect(saved.text).not.toContain(`body.md line ${wide}:`);
    // Each row's cells changed with its table, so no line says every other block is as it was.
    expect(saved.text).not.toContain("every other block");
  },
);

it("a page change that widens no table says nothing of tables, and every other block is as it was", async () => {
  const file = wordFile("Guide.docx", [para("Plan"), table(WIDE)].join(""));
  await runAo(["open", file], {});
  editBody(file, toLetter);
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  expect(saved.text).toContain("Saved Guide.docx: 1 change,");
  expect(saved.text).not.toMatch(/table/u);
  expect(saved.text).toContain("every other block");
});

it("the tables a content control holds keep their share of the text's width as the others do", async () => {
  const control = `<w:sdt><w:sdtPr><w:id w:val="4242"/></w:sdtPr><w:sdtContent>${table(FULL)}${table(HALF)}</w:sdtContent></w:sdt>`;
  const file = wordFile("Guide.docx", [para("The kit"), control, para("End")].join(""));
  await runAo(["open", file], {});
  const at = bodyLines(file).findIndex((l) => l.includes("content control")) + 1;
  editBody(file, toLetter);
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  const [full, half] = tablesOf(file);
  expect(sum(full?.grid ?? [])).toBe(LETTER_TEXT);
  for (const r of full?.rows ?? []) expect(sum(r)).toBe(LETTER_TEXT);
  expect(Math.abs(sum(half?.grid ?? []) / LETTER_TEXT - sum(HALF) / A4_TEXT)).toBeLessThan(
    1 / LETTER_TEXT,
  );
  // Each at the control's line, which stands for what it holds.
  expect(saved.text).toContain("Saved Guide.docx: 3 changes,");
  expect(
    saved.text.match(new RegExp(`body\\.md line ${at}: its table widened`, "gu")),
  ).toHaveLength(2);
});

/** The w:tbl element whose cells hold `word`. */
const tableXml = (file: string, word: string): string =>
  mainXml(file)
    .split("</w:tbl>")
    .find((t) => t.includes(word))
    ?.replace(/^[\s\S]*<w:tbl>/u, "") ?? "";

it("a table Word sizes to its words keeps its widths through a page change and back; one of fixed cells widens", async () => {
  // AutoFit as Word writes it: no table width, no cell width, no fixed layout. Its grid is Word's last layout.
  const autoCell = (text: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${para(text)}</w:tc>`;
  const auto = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr>${autoCell("Auto one")}${autoCell("Auto two")}</w:tr></w:tbl><w:p/>`;
  // No table width or fixed layout, but each cell a fixed width, filling the A4 text: Word holds the cells to it.
  const cells = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid><w:tr>${cell(4513, "Fixed one")}${cell(4513, "Fixed two")}</w:tr></w:tbl><w:p/>`;
  const file = wordFile("Guide.docx", [para("Kit"), auto, para("Plan"), cells].join(""));
  const before = tableXml(file, "Auto one");
  await runAo(["open", file], {});
  editBody(file, toLetter);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(tableXml(file, "Auto one")).toBe(before);
  expect(sum(tablesOf(file)[1]?.grid ?? [])).toBe(LETTER_TEXT);
  editBody(file, (lines) =>
    lines.map((l) => (l.includes("⟦end of the document⟧") ? l.replace("Letter", "A4") : l)),
  );
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(tableXml(file, "Auto one")).toBe(before);
});
