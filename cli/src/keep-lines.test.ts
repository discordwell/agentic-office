// Word's Keep lines together (w:keepLines) as the folder's look words: [keep lines together] on a line keeps that
// paragraph on one page, and on a style's styles.md line every paragraph of the style; taken off as it was put on.
// Tracked, a paragraph's is recorded as Word records a paragraph's formatting, w:pPrChange with the old properties.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SECTION =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const POEM = "The tide comes in across the flats and fills the channel by the mill.";
const note = (keep = ""): string =>
  wordFileWithParts(
    "Tides.docx",
    `${para("Low water is two hours after the bridge opens.")}${para(POEM, keep)}${para("High water floods the lower car park.")}${SECTION}`,
    [],
  );
/** The paragraph that holds `words`, its properties less any record of their change. */
const pPrOf = (file: string, words: string): string => {
  const p = (mainXml(file).match(/<w:p\b[\s\S]*?<\/w:p>/gu) ?? []).find((x) => x.includes(words));
  return p === undefined ? "" : (/<w:pPr>[\s\S]*<\/w:pPr>/u.exec(p)?.[0] ?? "");
};
const own = (pPr: string): string => pPr.replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/u, "");

describe("keep lines together on a line", () => {
  it.each([[[]], [["--track"]]] as const)(
    "keeps the paragraph on one page, and taken off, lets it break again (%j)",
    async (flags) => {
      const file = note();
      await runAo(["open", file, ...flags], {});
      editBody(file, (ls) =>
        ls.map((l) =>
          l.includes(POEM) ? l.replace(/^(\{[0-9a-z]{6}\}) /u, "$1 [keep lines together] ") : l,
        ),
      );
      const kept = await runAo(["save", file], {});
      expect(kept.exit, kept.text).toBe(0);
      expect(own(pPrOf(file, POEM))).toMatch(/<w:keepLines\/>/u);
      // Tracked, Word's record of a paragraph's formatting: the old properties, which had no keep.
      const change = /<w:pPrChange[\s\S]*?<\/w:pPrChange>/u.exec(pPrOf(file, POEM))?.[0];
      expect(change === undefined ? null : /keepLines/u.test(change)).toBe(
        flags.length > 0 ? false : null,
      );
      expect(bodyLines(file).find((l) => l.includes(POEM))).toMatch(/\[keep lines together\] /u);
      editBody(file, (ls) => ls.map((l) => l.replace("[keep lines together] ", "")));
      const off = await runAo(["save", file], {});
      expect(off.exit, off.text).toBe(0);
      expect(own(pPrOf(file, POEM))).not.toMatch(/<w:keepLines/u);
    },
  );

  it("shows on the line of a Word file's paragraph that keeps its lines", async () => {
    const file = note("<w:keepLines/>");
    await runAo(["open", file], {});
    expect(bodyLines(file).find((l) => l.includes(POEM))).toMatch(/\[keep lines together\] /u);
  });
});

describe("keep lines together on a style's line in styles.md", () => {
  it("keeps every paragraph of the style on one page", async () => {
    const file = note();
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "styles.md");
    const lines = readFileSync(path, "utf8").split("\n");
    chmodSync(path, 0o644);
    writeFileSync(
      path,
      lines
        .map((l) =>
          /^no marker\s/u.test(l)
            ? l.replace(/ · (\d+ lines?)$/u, " · keep lines together · $1")
            : l,
        )
        .join("\n"),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const normal = /<w:style [^>]*w:styleId="Normal"[\s\S]*?<\/w:style>/u.exec(
      mainXml(file, "/word/styles.xml"),
    )?.[0];
    expect(normal).toMatch(/<w:keepLines\/>/u);
    expect(readFileSync(path, "utf8")).toMatch(/^no marker\s+Normal · .*keep lines together/mu);
  });
});
