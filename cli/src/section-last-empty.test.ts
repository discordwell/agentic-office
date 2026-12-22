// A document that ends with a section break and nothing after it: its last section is the one the body's own section
// properties hold, so what the agent writes on ⟦end of the document⟧ sets that one, never the section before the break.
import { appendFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const BREAK =
  '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:pPr></w:p>';

/** The properties of the section the break ends and of the last one, without what a pending change records. */
const sections = (file: string): readonly string[] =>
  mainXml(file)
    .replace(/<w:sectPrChange.*?<\/w:sectPrChange>/gu, "")
    .match(/<w:sectPr>.*?<\/w:sectPr>/gu) ?? [];
const margins = (file: string): readonly (string | undefined)[] =>
  sections(file).map((s) => /w:top="(\d+)"/u.exec(s)?.[1]);

async function saved(file: string, args: readonly string[]): Promise<string> {
  const out = await runAo(["save", file, ...args], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
async function opened(): Promise<string> {
  const file = wordFile("Rules.docx", p("The hall opens at nine.") + BREAK);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as const)("the last section of a document that ends with a section break, %s,", (_, args) => {
  it("takes the page setup written on the document's last line", async () => {
    const file = await opened();
    editBody(file, (lines) =>
      lines.map((l) => (l.includes("⟦end of") ? l.replace("margins 72 pt", "margins 60 pt") : l)),
    );
    await saved(file, args);
    expect(margins(file)).toEqual(["1440", "1200"]);
    const lines = bodyLines(file);
    expect(lines.find((l) => l.includes("⟦section break"))).toContain("margins 72 pt");
    expect(lines.find((l) => l.includes("⟦end of"))).toContain("margins 60 pt");
  });

  it("and the section before the break each take their own line's in one save", async () => {
    const file = await opened();
    editBody(file, (lines) =>
      lines.map((l) => l.replace("margins 72 pt", l.includes("⟦end of") ? "margins 60 pt" : "margins 50 pt")),
    );
    await saved(file, args);
    expect(margins(file)).toEqual(["1000", "1200"]);
  });

  it("takes a header of its own", async () => {
    const file = await opened();
    editBody(file, (lines) => lines.map((l) => l.replace("] ⟦end of", " · own header] ⟦end of")));
    await saved(file, args);
    expect(sections(file).map((s) => s.includes("w:headerReference"))).toEqual([false, true]);
  });

  it("takes the header written for it in header-footer.md", async () => {
    const file = await opened();
    const lines = join(`${file}.ao`, "header-footer.md");
    appendFileSync(lines, "[section 2 · header] Rules of the hall\n");
    expect(await saved(file, args)).toContain("new header of its section");
    expect(sections(file).map((s) => s.includes("w:headerReference"))).toEqual([false, true]);
  });
});
