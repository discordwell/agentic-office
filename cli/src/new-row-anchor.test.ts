// A new table row written with an anchor no block has is refused: the refusal says that a new row is written with no
// anchor, and the line it gives to write instead is that row without one, which then saves.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Item", "Count")}${row("Bailer", "1")}</w:tbl>`;

it("a new row written with an anchor no block has is refused with that row to write, which then saves", async () => {
  const file = wordFile("Boat store.docx", `<w:p><w:r><w:t>The store holds:</w:t></w:r></w:p>${TABLE}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.flatMap((l) => (l.includes("| Bailer |") ? [l, "{qx7qx7} | Spare fender | 2 |"] : [l])),
  );
  const held = await runAo(["save", file], {});
  expect(held.text).toContain("{qx7qx7} is not an anchor of the body. A new row is written with no anchor, as | cell | cell |.");
  const instead = /^ {2}write instead: (.*)$/mu.exec(held.text)?.[1];
  expect(instead).toBe("| Spare fender | 2 |");
  editBody(file, (lines) => lines.map((l) => (l === "{qx7qx7} | Spare fender | 2 |" ? (instead ?? l) : l)));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(mainXml(file)).toContain("Spare fender");
});
