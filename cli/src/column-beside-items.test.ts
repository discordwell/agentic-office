// A column taken out of a table, or put into one: the paragraphs of the other columns stay in their lists, at their
// levels and in their styles, whichever side of it they stand on.
import { afterEach, describe, expect, it } from "vitest";
import { editBody, removeCopies } from "./testing/files.ts";
import { item, numbersOf, otherTool, para, SAVES } from "./testing/lists.ts";
import { mainXml } from "./testing/word.ts";
import { level } from "./testing/word-notes.ts";
import { runAo } from "./cli.ts";

afterEach(removeCopies);

const cell = (...paragraphs: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${paragraphs.join("")}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;

/** Three columns: names, a numbered list of tasks going on from the body's, and days in the Subtitle style. */
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${[
  row(cell(para("Who")), cell(para("What")), cell(para("When"))),
  row(
    cell(para("Odo")),
    cell(item("Oil the gate.", 7), item("Mend the net.", 7)),
    cell(para("In May", '<w:pStyle w:val="Subtitle"/>')),
  ),
  row(cell(para("Wenna")), cell(para("Rest")), cell(para("In June"))),
].join("")}</w:tbl>`;

const chores = (): string =>
  otherTool(
    "Chores.docx",
    item("Sweep the porch.", 7) + TABLE + item("Lock the shed.", 7),
    `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="hybridMultilevel"/>${level(0, "%1.", 567, 567)}</w:abstractNum>`,
    '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
  );

/** Each paragraph's list and style, by its words. */
const looks = (file: string): Record<string, string> =>
  Object.fromEntries(
    [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)].map((m) => [
      m[0].replace(/<[^>]*>/gu, ""),
      `${/<w:numId w:val="(\d+)"/u.exec(m[0])?.[1] ?? "-"} ${/<w:pStyle w:val="(\w+)"/u.exec(m[0])?.[1] ?? "-"}`,
    ]),
  );

/** The file's table with each row line's cells through `edit`, and what the save said. */
async function edited(
  file: string,
  edit: (cells: string[], row: number) => string[],
  flags: readonly string[],
): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  let at = 0;
  editBody(file, (lines) =>
    lines.map((l) => {
      const m = /^(\{\w+\}) \| (.*) \|$/u.exec(l);
      if (m === null) return l;
      return `${m[1]} | ${edit((m[2] ?? "").split(" | "), at++).join(" | ")} |`;
    }),
  );
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

describe.each(SAVES)("a table's column, a $how save,", ({ flags }) => {
  it.each([
    ["before the items", 0, "Odo"],
    ["after the items", 2, "In May"],
  ])("taken out %s leaves them in their list", async (_, col) => {
    const file = chores();
    const was = looks(file);
    const text = await edited(file, (cells) => cells.filter((_c, k) => k !== col), flags);
    const now = looks(file);
    for (const words of ["Oil the gate.", "Mend the net.", "Rest", "Lock the shed."])
      expect([words, now[words]]).toEqual([words, was[words]]);
    expect(await numbersOf(file, "Oil the gate.", "Lock the shed.")).toEqual(["2.", "4."]);
    expect(text).not.toMatch(/numbered list|joined the list|out of its list|style set/u);
  });

  it("put in before the items leaves them in their list, and the last column in its style", async () => {
    const file = chores();
    const was = looks(file);
    const text = await edited(
      file,
      (cells, row) => [cells[0] ?? "", ["Where", "Yard", "Home"][row] ?? "", ...cells.slice(1)],
      flags,
    );
    const now = looks(file);
    for (const words of ["Oil the gate.", "Mend the net.", "In May", "In June"])
      expect([words, now[words]]).toEqual([words, was[words]]);
    expect(text).not.toMatch(/numbered list|joined the list|out of its list|style set/u);
  });
});
