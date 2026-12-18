// Columns added and deleted at several places in one save are column edits of the table, not a new table in its
// place: its cells and their properties stay, and a kept cell's words may change in the same save. Tracked, each new
// column's cells carry Word's inserted cell mark and each deleted one's its deleted cell mark, and the folder leaves a
// cell pending deletion out of its row's line, as Accept leaves it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (t: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="EAF1DD"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p></w:tc>`;
const TIMES = [
  ["Day", "Stall", "Hours"],
  ["Friday", "Bakery", "8 to 12"],
  ["Sunday", "Flowers", "9 to 1"],
];
const FILE = (): string =>
  wordFile(
    "Market stalls.docx",
    `<w:p><w:r><w:t>Stalls this month.</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${TIMES.map(
      (r) => `<w:tr>${r.map(cell).join("")}</w:tr>`,
    ).join("")}</w:tbl><w:p><w:r><w:t>See you there.</w:t></w:r></w:p>`,
  );
const OTHER: Readonly<Record<string, string>> = {
  Day: "Jour",
  Stall: "Étal",
  Hours: "Heures",
  Friday: "Vendredi",
  Bakery: "Boulangerie",
  "8 to 12": "8 h à 12 h",
  Sunday: "Dimanche",
  Flowers: "Fleurs",
  "9 to 1": "9 h à 13 h",
};
/** A cell in the other language, its fill kept before its words as the row line shows it. */
const other = (c: string): string => {
  const [, fill = "", words = ""] = /^(\[[^\]]*\] )?(.*)$/u.exec(c) ?? [];
  return `${fill}${OTHER[words] ?? words}`;
};

/** Each row line's cells through `f`. */
const cells =
  (f: (cs: string[]) => string[]) =>
  (ls: string[]): string[] =>
    ls.map((l) => {
      const m = /^(\{[0-9a-z]{6}\} )\| (.*) \|$/u.exec(l);
      return m === null ? l : `${m[1]}| ${f((m[2] ?? "").split(" | ")).join(" | ")} |`;
    });

/** The table's rows, each cell's words, and how many of its cells carry each mark. */
function table(file: string): { rows: string[][]; ins: number; del: number; shaded: number } {
  const xml = /<w:tbl>[\s\S]*<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  const rows = [...xml.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((tr) =>
    [...tr[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((tc) =>
      [...tc[0].matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(""),
    ),
  );
  return {
    rows,
    ins: (xml.match(/<w:cellIns /gu) ?? []).length,
    del: (xml.match(/<w:cellDel /gu) ?? []).length,
    shaded: (xml.match(/w:fill="EAF1DD"/gu) ?? []).length,
  };
}

async function saved(
  edit: (ls: string[]) => string[],
  track: boolean,
): Promise<{ file: string; text: string }> {
  const file = FILE();
  await runAo(["open", file, ...(track ? ["--track"] : [])], {});
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit).toBe(0);
  expect(out.text).not.toContain('deleted "the table"');
  return { file, text: out.text };
}

describe("columns added or deleted at several places in one save", () => {
  it("three columns added at the end are inserted beside the table's own, whose cells stay", async () => {
    const { file } = await saved(
      cells((cs) => [...cs, ...cs.map(other)]),
      false,
    );
    const t = table(file);
    expect(t.rows).toEqual(TIMES.map((r) => [...r, ...r.map(other)]));
    expect(t.shaded).toBeGreaterThanOrEqual(9);
  });

  it("tracked, each new column's cells are inserted cells", async () => {
    const { file } = await saved(
      cells((cs) => [...cs, ...cs.map(other)]),
      true,
    );
    const t = table(file);
    expect(t.rows).toEqual(TIMES.map((r) => [...r, ...r.map(other)]));
    expect(t.ins).toBe(9);
    expect(t.del).toBe(0);
  });

  it("columns each written after its own go in at their places", async () => {
    const { file } = await saved(
      cells((cs) => cs.flatMap((c) => [c, other(c)])),
      false,
    );
    expect(table(file).rows).toEqual(TIMES.map((r) => r.flatMap((c) => [c, other(c)])));
  });

  it("two columns deleted leave the third column's cells as they were", async () => {
    const { file } = await saved(
      cells((cs) => [cs[1] ?? ""]),
      false,
    );
    const t = table(file);
    expect(t.rows).toEqual(TIMES.map((r) => [r[1]]));
    expect(t.shaded).toBe(3);
  });

  it("tracked, two columns deleted are deleted cells, and the folder shows the column left", async () => {
    const { file } = await saved(
      cells((cs) => [cs[1] ?? ""]),
      true,
    );
    const t = table(file);
    expect(t.del).toBe(6);
    expect(t.rows.map((r) => r.length)).toEqual([3, 3, 3]);
    const rows = (await reopenedLines(file)).filter((l) => /^\{[0-9a-z]{6}\} \|/u.test(l));
    expect(rows.map((l) => l.split(" | ").length)).toEqual([2, 2, 2]);
  });

  it("two columns added and a kept cell's words changed in the same save", async () => {
    const edit = cells((cs) => [
      ...cs.map((c) => c.replace("8 to 12", "8 to 11")),
      other(cs[0] ?? ""),
      other(cs[2] ?? ""),
    ]);
    const { file } = await saved(edit, false);
    expect(table(file).rows).toEqual([
      ["Day", "Stall", "Hours", "Jour", "Heures"],
      ["Friday", "Bakery", "8 to 11", "Vendredi", "8 h à 12 h"],
      ["Sunday", "Flowers", "9 to 1", "Dimanche", "9 h à 13 h"],
    ]);
  });
});
