// A new line's look in a receipt is the look its line has in the saved file: what its [ ] asked, not the look that most
// lines of its style share, which it began with. A line that asked for none is said with the shared look, as it took it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (pPr: string, text: string): string =>
  `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const RULE = '<w:ind w:left="709" w:hanging="709"/><w:jc w:val="both"/>';
const MEANING = '<w:spacing w:after="80"/><w:ind w:left="1418"/><w:jc w:val="both"/>';
const CAIRNS = [
  para(RULE, "In these words of the path keepers:"),
  para(MEANING, "“Cairn” means a heap that marks the way."),
  para(MEANING, "“Stile” means steps over a wall."),
  ...["Tighten a stile by May.", "Keep a cairn as it is.", "Bar no gate."].map((t) => para(RULE, t)),
].join("");

/** The keepers' file with `line` written under the stile's meaning, saved: the receipt, and the look it gives the line. */
async function withLine(line: string) {
  const file = wordFile("Cairns.docx", CAIRNS);
  await runAo(["open", file], {});
  editBody(file, inserted("steps over a wall", line));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  const said = saved.text.split("\n").find((l) => l.includes("new line ")) ?? "";
  const now = bodyLines(file).find((l) => l.includes("a plank over a beck")) ?? "";
  return { file, said, now };
}

describe("a new line's look in the receipt", () => {
  it("is what its line asked and the file holds, not what most lines have", async () => {
    const look = "indent 70.9 pt · 4 pt after · justified";
    const { file, said, now } = await withLine(`[${look}] “Clapper” means a plank over a beck.`);
    expect(now).toContain(`[${look}]`);
    expect(said).toContain(`(Normal · ${look})`);
    expect(mainXml(file).match(/<w:ind w:left="1418"\/>/gu)).toHaveLength(3);
  });

  it("holds a face its line asked, once, and its style", async () => {
    const { said, now } = await withLine(
      "[Georgia 14 pt · colour 1F3864 · centered] “Clapper” means a plank over a beck.",
    );
    const look = /\[([^\]]+)\]/u.exec(now)?.[1] ?? "";
    expect(look).toContain("Georgia 14 pt · colour 1F3864");
    expect(look).toContain("centered");
    expect(said).toContain(`(Normal · ${look})`);
  });

  it("is the shared look, as before, for a line that asked for none", async () => {
    const { said } = await withLine("“Clapper” means a plank over a beck.");
    expect(said).toMatch(/\(Normal · [^)]*justified\)/u);
  });
});
