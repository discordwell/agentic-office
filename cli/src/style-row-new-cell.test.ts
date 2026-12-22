// A look typed in styles.md for a style that only a cell of the save's new table row, or of its new table, takes is
// written in that save, as it is for a new line's.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { newFile, styleXml, typeRows } from "./testing/new-file.ts";

afterEach(removeCopies);

const TITLE = "[Title]     Constantia 26 · colour 1F3864";

function looks(file: string): void {
  const title = styleXml(file, "Title");
  expect(title).toContain('w:ascii="Constantia"');
  expect(title).toContain('<w:sz w:val="52"/>');
  expect(title).toContain('<w:color w:val="1F3864"/>');
}

it("a style only a new row's cell takes gets its typed look in the same save", async () => {
  const file = await newFile("Loom log.docx", ["The warp slipped.", "", "| Bobbin | Twill |", "| 1 | loose |"]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.flatMap((l) => (l.endsWith("| loose |") ? [l, "| [Title] 2 | tight |"] : [l])));
  typeRows(file, [TITLE]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain('new row of the table: "2 | tight"');
  expect(saved.text).toContain('note: style "Title"');
  looks(file);
});

it("a style only a new table's cell takes gets its typed look in the same save", async () => {
  const file = await newFile(
    "Loom log.docx",
    ["The warp slipped.", "", "| Bobbin | Twill |", "| [Title] 1 | loose |"],
    [TITLE],
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  looks(file);
});
