// A line nobody changed is never reported, a header table's rows among them, as not written or "covered by a merged
// cell".
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const HEADER = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell("Construction manual")}${cell("Chapter 5")}</w:tr></w:tbl><w:p/>`;

describe("lines nobody changed", () => {
  it("a save of one body line reports nothing of a header's table rows", async () => {
    const file = wordFile(
      "Manual.docx",
      "<w:p><w:r><w:t>Risks come from the Department.</w:t></w:r></w:p>",
      HEADER,
    );
    await runAo(["open", file], {});
    expect(readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8")).toContain(
      "| Construction manual | Chapter 5 |",
    );
    editBody(file, (lines) => lines.map((l) => l.replace("the Department", "this Department")));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("Not written");
    expect(saved.exit).toBe(0);
  });

  it("a header's table cell is written like a body cell's", async () => {
    const file = wordFile("Manual.docx", "<w:p><w:r><w:t>Body.</w:t></w:r></w:p>", HEADER);
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "header-footer.md");
    chmodSync(path, 0o644);
    writeFileSync(path, readFileSync(path, "utf8").replace("Chapter 5", "Chapter 6"));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("Not written");
    expect(readFileSync(path, "utf8")).toContain("| Construction manual | Chapter 6 |");
  });
});
