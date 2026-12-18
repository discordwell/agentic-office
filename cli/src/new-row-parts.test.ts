// A new row's cell holds its paragraphs as the row line gives them: ¶ between a cell's parts writes each as a
// paragraph of that cell.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell("When")}${cell("What")}</w:tr><w:tr>${cell("May")}${cell("Planting")}</w:tr></w:tbl>`;

describe("a new row line with ¶ in a cell", () => {
  it("writes each of the cell's parts as a paragraph of that cell", async () => {
    const file = wordFile("Plan.docx", `${para("Schedule.")}${TABLE}${para("End.")}`);
    await runAo(["open", file], {});
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("| May |"));
      return [...ls.slice(0, at + 1), "| June | Pruning ¶ Our date: ____ |", ...ls.slice(at + 1)];
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const tc = [...mainXml(file).matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].find((m) =>
      m[0].includes("Pruning"),
    );
    const words = [...(tc?.[0] ?? "").matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) =>
      [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
    );
    expect(words).toEqual(["Pruning", "Our date: ____"]);
  });
});
