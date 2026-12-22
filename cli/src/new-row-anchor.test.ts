// A new table row written with an anchor no block has comes into the table in the same save, and the receipt says that
// its line was read as written with none.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Item", "Count")}${row("Bailer", "1")}</w:tbl>`;

it("a new row written with an anchor no block has is written, and the receipt says so of its anchor", async () => {
  const file = wordFile("Boat store.docx", `<w:p><w:r><w:t>The store holds:</w:t></w:r></w:p>${TABLE}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.flatMap((l) => (l.includes("| Bailer |") ? [l, "{qx7qx7} | Spare fender | 2 |"] : [l])),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("{qx7qx7} is no anchor of this document: its line was read as written with none");
  expect(mainXml(file)).toMatch(/Bailer[\s\S]*<w:tr\b[\s\S]*Spare fender[\s\S]*<\/w:tbl>/u);
});
