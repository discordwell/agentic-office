// A header-footer.md line takes its style and look in [ ] as a body line does: a [ ] after its placement's, as
// [section 1 · header] [Header] words, holds words of that [ ], and the style a header's lines take is no word of
// its text; so is [Header] in the placement's own [ ]. A sign typed as text, \[, stays text.
import { chmodSync, existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SECTION =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const speech = (): string =>
  wordFileWithParts(
    "Lock opening.docx",
    `${["Friends, thank you for coming.", "We open the lock at noon.", "Mind the step."].map(para).join("")}${SECTION}`,
    [],
  );

const hfPath = (file: string): string => join(`${file}.ao`, "header-footer.md");
function addLine(file: string, line: string): void {
  expect(existsSync(hfPath(file)), "the folder holds header-footer.md").toBe(true);
  chmodSync(hfPath(file), 0o644);
  writeFileSync(hfPath(file), `${readFileSync(hfPath(file), "utf8")}${line}\n`);
}
/** The header part's paragraph: its style, its alignment and its words. */
function header(file: string): { style?: string; jc?: string; words: string } {
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const target = /Type="[^"]*\/header" Target="([^"]+)"/u.exec(rels)?.[1] ?? "none";
  const p = /<w:p[ >][\s\S]*?<\/w:p>/u.exec(mainXml(file, `/word/${target}`))?.[0] ?? "";
  const style = /<w:pStyle w:val="([^"]+)"/u.exec(p)?.[1];
  const jc = /<w:jc w:val="([^"]+)"/u.exec(p)?.[1];
  const words = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
  return { ...(style === undefined ? {} : { style }), ...(jc === undefined ? {} : { jc }), words };
}
/** header-footer.md's lines, anchors off, its ↳ lines left out. */
const lines = (file: string): string[] =>
  readFileSync(hfPath(file), "utf8")
    .split("\n")
    .filter((l) => l !== "" && !l.trimStart().startsWith("↳"))
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

describe("a new header-footer.md line", () => {
  for (const flags of [[], ["--track"]])
    it(`takes [Header] after its placement as its style, not as words (${flags.join("") || "direct"})`, async () => {
      const file = speech();
      await runAo(["open", file, ...flags], {});
      addLine(file, "[section 1 · header] [Header] Page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧");
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(header(file)).toEqual({ style: "Header", words: "Page 1 of 1" });
      expect(lines(file)).toEqual([
        '[section 1 · header] Page ⟦field PAGE: "1"⟧ of ⟦field NUMPAGES: "1"⟧',
      ]);
    });

  it("takes [Header] in its placement's own [ ] the same way", async () => {
    const file = speech();
    await runAo(["open", file], {});
    addLine(file, "[section 1 · header · Header] Page ⟦field PAGE⟧");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(header(file)).toEqual({ style: "Header", words: "Page 1" });
  });

  it("takes look words in a [ ] after its placement as its look", async () => {
    const file = speech();
    await runAo(["open", file], {});
    addLine(file, "[section 1 · header] [right-aligned] Lock opening, Saturday");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(header(file)).toEqual({ style: "Header", jc: "right", words: "Lock opening, Saturday" });
  });

  it("keeps a sign typed as text, \\[, as words", async () => {
    const file = speech();
    await runAo(["open", file], {});
    addLine(file, "[section 1 · header] \\[Draft] Lock opening");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(header(file).words).toBe("[Draft] Lock opening");
  });
});
