// An empty paragraph's height is its mark's: a size typed in its line's [ ] is written there and shown, and the one the
// save writes under a table that ends the document is 1 pt high, so it starts no page of its own.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { aoMade, para } from "./testing/lists.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A file of two lines with an empty paragraph between, opened. */
async function gapped(...flags: string[]): Promise<string> {
  const file = wordFile("Notice.docx", `${para("Above.")}<w:p/>${para("Below.")}`);
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  return file;
}
const EMPTY = /^\{[0-9a-z]{6}\}(?: \[[^\]]*\])? *$/u;
/** The file saved with its empty line's [ ] and words as given: the answer's words. */
async function sized(file: string, rest: string): Promise<string> {
  editBody(file, (ls) => ls.map((l) => (EMPTY.test(l) ? `${l.slice(0, 8)}${rest}` : l)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
/** The paragraph between Above. and Below. as the file has it. */
const between = (file: string): string =>
  /Above\.<\/w:t><\/w:r><\/w:p>(.*?)<w:p><w:r><w:t[^>]*>Below\./su.exec(mainXml(file))?.[1] ?? "";

describe("a size typed on an empty line", () => {
  it("is written on the paragraph's mark, said, and shown", async () => {
    const file = await gapped();
    const text = await sized(file, " [Arial 3 pt]");
    expect(text).toMatch(/line 2: the line made Arial, 3 pt/u);
    expect(between(file)).toMatch(
      /^<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Arial"[^>]*\/><w:sz w:val="6"\/><w:szCs w:val="6"\/><\/w:rPr><\/w:pPr><\/w:p>$/u,
    );
    expect(bodyLines(file)[1]).toMatch(/^\{[0-9a-z]{6}\} \[Arial 3 pt\] *$/u);
  });

  it("is written beside the space typed with it", async () => {
    const file = await gapped();
    await sized(file, " [3 pt · 0 pt after]");
    expect(between(file)).toMatch(/<w:spacing w:after="0"\/><w:rPr><w:sz w:val="6"\/>/u);
  });

  it("is a tracked change in a tracked save", async () => {
    const file = await gapped("--track");
    await sized(file, " [3 pt]");
    expect(between(file)).toMatch(
      /<w:rPr><w:sz w:val="6"\/><w:szCs w:val="6"\/><w:rPrChange [^>]*><w:rPr\/><\/w:rPrChange><\/w:rPr>/u,
    );
  });

  it("goes with the words that take it off", async () => {
    const file = await gapped();
    await sized(file, " [3 pt]");
    const text = await sized(file, "");
    expect(text.match(/^- body\.md line 2:/gmu)).toHaveLength(1);
    expect(between(file)).not.toContain("w:sz");
    expect(bodyLines(file)[1]).toMatch(/^\{[0-9a-z]{6}\} *$/u);
  });
});

describe("the empty paragraph under a table that ends the document", () => {
  const TABLE = ["| Item | Count |", "| Rope | 2 |"];

  it("is 1 pt high with no space around it", async () => {
    const file = await aoMade("Stock.docx", ["Stock.", ...TABLE]);
    const last = mainXml(file).split("</w:tbl>").at(-1) ?? "";
    expect(last).toMatch(
      /^<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"\/><w:rPr><w:sz w:val="2"\/>/u,
    );
    expect(last).not.toContain("w:vanish");
  });

  it("takes no room under rows of an exact height, as a sheet of labels has", async () => {
    const file = await aoMade("Labels.docx", ["[rows 40 mm] ⟦table⟧", ...TABLE]);
    const last = mainXml(file).split("</w:tbl>").at(-1) ?? "";
    expect(last).toMatch(/<w:rPr><w:vanish\/><w:sz w:val="2"\/>/u);
  });

  it("hands none of its look to words written after it, nor to words typed in it", async () => {
    const file = await aoMade("Labels.docx", ["[rows 40 mm] ⟦table⟧", ...TABLE]);
    editBody(file, (ls) =>
      ls.flatMap((l) => (EMPTY.test(l) ? [`${l.slice(0, 8)} Typed in it.`, "Written after."] : [l])),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    for (const words of ["Typed in it.", "Written after."]) {
      const run = new RegExp(`<w:r>(?:(?!</w:r>).)*${words}`, "su").exec(mainXml(file))?.[0] ?? "";
      expect(run).not.toMatch(/w:sz|w:vanish/u);
      expect(bodyLines(file).some((l) => l.endsWith(`} ${words}`))).toBe(true);
    }
  });
});
