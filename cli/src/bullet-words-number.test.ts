// A new bullet whose words start with a word and a number, "On 4 May the hedge was cut.", is a bullet of those words:
// the save keeps every word in the paragraph, whether the numbers of such bullets go on from each other or not, and
// refuses none of them. A word a document numbers its parts by ("Step 1"), or one the document's own list labels start
// with ("Lot 2"), still types a list's own number.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new Word file whose body.md holds `lines` above its end line, saved; the file and the save's answer. */
async function savedNew(lines: readonly string[]) {
  const file = written("Yard notes.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file], {});
  return { file, out };
}

/** Each paragraph's words, in order. */
const paragraphs = (xml: string): string[] =>
  [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([p]) =>
    [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
  );

describe("a new bullet that starts with a word and a number", () => {
  it("keeps its words in a run of three whose numbers go on", async () => {
    const days = [
      "On 4 May the hedge was cut.",
      "On 5 May the pump was oiled.",
      "On 6 May the roof was patched.",
    ];
    const { file, out } = await savedNew(["Yard notes", ...days.map((d) => `- ${d}`)]);
    expect(out.exit).toBe(0);
    expect(paragraphs(mainXml(file))).toEqual(expect.arrayContaining(days));
    for (const d of days) expect(bodyLines(file).some((l) => l.endsWith(`⟨•⟩ ${d}`))).toBe(true);
  });

  it("is saved when another bullet stands between two whose numbers do not go on", async () => {
    const lines = [
      "On 4 May the hedge was cut.",
      "The pump was oiled.",
      "On 7 May the roof was patched.",
    ];
    const { file, out } = await savedNew(["Yard notes", ...lines.map((d) => `- ${d}`)]);
    expect(out.text).not.toContain("does not follow");
    expect(out.exit).toBe(0);
    expect(paragraphs(mainXml(file))).toEqual(expect.arrayContaining(lines));
  });

  it("is a list's number where the word is one a document numbers its parts by", async () => {
    const { file, out } = await savedNew([
      "Yard notes",
      "- Step 1 Close the valve.",
      "- Step 2 Drain the tank.",
    ]);
    expect(out.exit).toBe(0);
    expect(paragraphs(mainXml(file))).toEqual(
      expect.arrayContaining(["Close the valve.", "Drain the tank."]),
    );
    expect(bodyLines(file).some((l) => l.endsWith("- ⟨Step 2⟩ Drain the tank."))).toBe(true);
  });

  it("joins the document's own list where its labels start with that word", async () => {
    const item = (t: string): string =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const file = wordMadeFile("Sale list.docx", `${item("Oak bench")}${item("Pine table")}`, {
      numbering: {
        abstracts: `<w:abstractNum w:abstractNumId="9"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="Lot %1"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl></w:abstractNum>`,
        nums: '<w:num w:numId="9"><w:abstractNumId w:val="9"/></w:num>',
      },
    });
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, inserted("Pine table", "- Lot 3 Ash stool"));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const stool = [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].find(([p]) =>
      p.includes("Ash stool"),
    )?.[0];
    expect(paragraphs(stool ?? "")).toEqual(["Ash stool"]);
    expect(stool).toContain('<w:numId w:val="9"/>');
  });
});
