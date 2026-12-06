// Lines and a new table after a table, in one save: a new table after the lines that follow a table goes after those
// lines, not at that table's place, whether the file had the table or an earlier save made it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string): string => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("When")}${cell("What")}</w:tr><w:tr>${cell("March")}${cell("Lists are sent.")}</w:tr></w:tbl>`;

/** A file whose table the file had, or one an earlier save made from row lines. */
async function withTable(made: boolean): Promise<string> {
  if (!made) {
    const file = wordFile("Plan.docx", `${para("Dates")}${TABLE}<w:p/>`);
    await runAo(["open", file], {});
    return file;
  }
  const file = wordFile("Plan.docx", `${para("Dates")}<w:p/>`);
  await runAo(["open", file], {});
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.includes("Dates") ? [l, "| When | What |", "| March | Lists are sent. |"] : [l],
    ),
  );
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

describe("lines and a new table after a table, in one save", () => {
  it.each([["the file had", false] as const, ["an earlier save made", true] as const])(
    "rows under the table %s, then a heading, a second table and a list item",
    async (_, made) => {
      const file = await withTable(made);
      editBody(file, (ls) =>
        ls.flatMap((l) =>
          l.includes("| March |")
            ? [
                l,
                "| April | The survey runs. |",
                "# Roles",
                "| Office | Sends the lists. |",
                "| Teachers | Run the survey. |",
                "- A point after the tables.",
              ]
            : [l],
        ),
      );
      const saved = await runAo(["save", file], {});
      expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
      expect(mainXml(file)).toMatch(
        /March[\s\S]*April[\s\S]*<\/w:tbl>[\s\S]*Roles[\s\S]*<w:tbl\b[\s\S]*Teachers[\s\S]*<\/w:tbl>[\s\S]*A point after the tables\./u,
      );
      expect(bodyLines(file).filter((l) => l.includes("⟦table"))).toHaveLength(2);
    },
  );
});
