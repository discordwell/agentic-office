// A new row's cell holds one paragraph, so a new row line with ¶ in a cell is held, and the line to write joins that
// cell's parts, not the row as written with its ¶.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell("When")}${cell("What")}</w:tr><w:tr>${cell("May")}${cell("Planting")}</w:tr></w:tbl>`;

describe("a new row line with ¶ in a cell", () => {
  it("is held, and the line to write joins the cell's parts", async () => {
    const file = wordFile("Plan.docx", `${para("Schedule.")}${TABLE}${para("End.")}`);
    await runAo(["open", file], {});
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("| May |"));
      return [...ls.slice(0, at + 1), "| June | Pruning ¶ Our date: ____ |", ...ls.slice(at + 1)];
    });
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("A new row's cell holds one paragraph");
    expect(saved.text).toContain("write instead: | June | Pruning Our date: ____ |");
    expect(bodyLines(file).some((l) => l === "| June | Pruning ¶ Our date: ____ |")).toBe(true);
  });
});
