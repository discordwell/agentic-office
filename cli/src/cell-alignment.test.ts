// A cell paragraph's own alignment shows in its row line's [ ], as a body line's does, and a save reads it back: a row
// line's [right-aligned] before a cell's words sets that cell's paragraph right and no other cell's, and the word taken
// off gives the paragraph its style's alignment again. So a column of figures written into a table's cells can be set
// right where the table does not do it for them.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string, jc?: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${jc === undefined ? "" : `<w:pPr><w:jc w:val="${jc}"/></w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (...cells: readonly string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[
  row(cell("Pitch"), cell("Pitch fee (£)", "center")),
  row(cell("Kite stall"), cell("12")),
  row(cell("Tea urn"), cell("140")),
].join("")}</w:tbl>`;
const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** Word's names for the two ends of a line. */
const ENDS: Readonly<Record<string, string>> = { start: "left", end: "right" };
/** A cell's alignment as its paragraph sets it: "left" where it sets none. */
const jcOf = (c: string): string => {
  const v = /<w:jc w:val="(\w+)"\/>/u.exec(c)?.[1] ?? "left";
  return ENDS[v] ?? v;
};

/** Each cell's alignment, by its words. */
function alignments(file: string): Record<string, string> {
  const cells = [...mainXml(file).matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((m) => m[0]);
  return Object.fromEntries(
    cells.map((c) => [
      [...c.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""),
      jcOf(c),
    ]),
  );
}

async function saved(file: string, edit: (line: string) => string): Promise<void> {
  editBody(file, (lines) => lines.map(edit));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
}

describe("a cell paragraph's alignment in its row line", () => {
  it("shows where the paragraph sets one its style does not give, and only there", async () => {
    const file = wordFile("Kite pitches.docx", `${para("The stalls this year.")}${TABLE}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const rows = bodyLines(file).filter((l) => l.includes(" | "));
    expect(rows.find((l) => l.includes("Pitch fee (£)"))).toMatch(
      /\| \[centered\] Pitch fee \(£\) \|$/u,
    );
    expect(rows.filter((l) => l.includes("[centered]") || l.includes("aligned"))).toHaveLength(1);
  });

  it("is set by [right-aligned] before a cell's words, on that cell alone, and taken off with the word", async () => {
    const file = wordFile("Kite pitches.docx", `${para("The stalls this year.")}${TABLE}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    await saved(file, (l) =>
      l.replace("| 12 |", "| [right-aligned] 12 |").replace("| 140 |", "| [right-aligned] 140 |"),
    );
    expect(alignments(file)).toEqual({
      Pitch: "left",
      "Pitch fee (£)": "center",
      "Kite stall": "left",
      "12": "right",
      "Tea urn": "left",
      "140": "right",
    });
    expect(bodyLines(file).find((l) => l.includes("Kite stall"))).toMatch(
      /\| \[right-aligned\] 12 \|$/u,
    );
    await saved(file, (l) =>
      l.replace("[right-aligned] 140", "140").replace("[centered] Pitch fee", "Pitch fee"),
    );
    expect(alignments(file)).toMatchObject({
      "Pitch fee (£)": "left",
      "12": "right",
      "140": "left",
    });
  });
});
