// A hand-set look taken off a Word line keeps its words' emphasis, as a deck's look put back does: a line set by hand
// in another face and size, its face words taken off, keeps its bold, italic and underlined words as its marks show
// them. (A heading style that gives a weight draws a kept mark through the style instead.)
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const FACE = '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="28"/>';
const run = (text: string, props = ""): string =>
  `<w:r><w:rPr>${FACE}${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const LINE = `<w:p>${run("Lamp rules, ")}${run("lit at dusk", "<w:b/>")}${run(", ")}${run("trimmed weekly", "<w:i/>")}${run(" and ")}${run("never left alone", '<w:u w:val="single"/>')}</w:p>`;
const AFTER = "<w:p><w:r><w:t>The keeper signs the log.</w:t></w:r></w:p>";

describe("a Word line's hand-set look taken off", () => {
  it("keeps its bold, italic and underlined words", async () => {
    const file = wordFile("Lamps.docx", `${LINE}${AFTER}`);
    await runAo(["open", file], {});
    const had = bodyLines(file).some((l) => l.includes("[Georgia 14 pt] Lamp rules"));
    editBody(file, (lines) => lines.map((l) => l.replace("[Georgia 14 pt] ", "")));
    const saved = await runAo(["save", file], {});
    const p =
      mainXml(file)
        .split("</w:p>")
        .find((x) => x.includes("Lamp rules")) ?? "";
    const runOf = (words: string): string => p.split("</w:r>").find((r) => r.includes(words)) ?? "";
    expect({
      had,
      exit: saved.exit,
      bold: runOf("lit at dusk").includes("<w:b/>"),
      italic: runOf("trimmed weekly").includes("<w:i/>"),
      underline: /<w:u w:val="single"\/>/u.test(runOf("never left alone")),
      face: p.includes("Georgia"),
    }).toEqual({ had: true, exit: 0, bold: true, italic: true, underline: true, face: false });
  });
});
