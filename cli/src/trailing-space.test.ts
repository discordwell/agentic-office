// A space a line shows at its end, as [ ]{highlight yellow}, goes when the line no longer shows it, though a file's
// lines are read with their trailing spaces off.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const LIT = '<w:highlight w:val="yellow"/>';
const cell = (p: string): string => `<w:tc>${p}</w:tc>`;
const BODY = `<w:p>${run("The pilot ends.")}${run(" ", LIT)}</w:p><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(`<w:p>${run("Term")}</w:p>`)}${cell(`<w:p>${run("Free trial.")}${run(" ", LIT)}</w:p>`)}</w:tr></w:tbl><w:p>${run("A plain line. ")}</w:p>`;

describe("a space a line shows at its end", () => {
  it("is deleted when the line no longer shows it, in a paragraph and in a cell", async () => {
    const file = wordFile("Pilot.docx", BODY);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l.replace("[ ]{highlight yellow}", "").replace("A plain line.", "A plain line, kept."),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(mainXml(file)).not.toContain("w:highlight");
    expect((await reopenedLines(file)).filter((l) => l.includes("highlight"))).toEqual([]);
    // A space the line never showed stays with the paragraph's words, as before.
    const words = [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map((m) =>
      [...m[0].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/gu)].map((t) => t[1]).join(""),
    );
    expect(words).toEqual(["The pilot ends.", "Term", "Free trial.", "A plain line, kept. "]);
  });
});
