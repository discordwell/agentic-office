// [6 pt after] in a cell's [ ] spaces that cell's paragraph alone, on one the file has, on one the save adds and in a new
// row, and the line shows it after: it was refused with [cells 6 pt after], which spaces every cell of the table.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (words: string, props = ""): string =>
  `<w:p>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}<w:r><w:t xml:space="preserve">${words}</w:t></w:r></w:p>`;
const cell = (...paras: readonly string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
const table = (...rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl><w:p/>`;
const HEAD = [cell(para("Question")), cell(para("Answer"))];
const ASKED = cell(para("What changed?"));
const FELL = "Swarms fell by a third.";
const HELP = "Twelve keepers asked for help.";

const read = (file: string): string => readFileSync(join(`${file}.ao`, "body.md"), "utf8");
/** The file opened, `from` in its body.md written as `to`, and saved: the receipt. */
async function saved(file: string, from: string | RegExp, to: string, ...flags: string[]) {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const had = read(file);
  const next = had.replace(from, to);
  expect(next, had).not.toBe(had);
  writeFileSync(join(`${file}.ao`, "body.md"), next);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
/** Each paragraph's words with the w:spacing it states of its own, "-" for none. */
function spaces(file: string): Record<string, string> {
  const paras = mainXml(file).match(/<w:p(?: [^>]*)?>(?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu) ?? [];
  return Object.fromEntries(
    paras.map((p) => {
      const now = p.replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/gu, "");
      const words = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
      return [words, /<w:spacing ([^>]*)\/>/u.exec(now)?.[1] ?? "-"];
    }),
  );
}

describe("a space written in a cell paragraph's [ ]", () => {
  for (const flags of [[], ["--track"]])
    it(`is that paragraph's alone${flags.length > 0 ? ", tracked" : ""}, and its line shows it`, async () => {
      const file = wordFile("hives.docx", table(HEAD, [ASKED, cell(para(FELL), para(HELP))]));
      const text = await saved(file, `| ${FELL}`, `| [6 pt after] ${FELL}`, ...flags);
      expect(text).toContain("spaced: 6 pt after");
      expect(spaces(file)).toEqual({
        Question: "-",
        Answer: "-",
        "What changed?": "-",
        [FELL]: 'w:after="120"',
        [HELP]: "-",
      });
      expect(read(file)).toContain(`| [6 pt after] ${FELL} ¶`);
    });

  it("goes with a paragraph the same save adds, and with a cell's other words", async () => {
    const file = wordFile("hives.docx", table(HEAD, [ASKED, cell(para(FELL))]));
    await saved(
      file,
      `| ${FELL} |`,
      `| [6 pt after] ${FELL} ¶ [centered · 12 pt before · line 1.5] ${HELP} |`,
    );
    const now = spaces(file);
    expect(now[FELL]).toBe('w:after="120"');
    expect(now[HELP]).toContain('w:before="240"');
    expect(now[HELP]).toContain('w:line="360"');
    expect(now["What changed?"]).toBe("-");
    expect(read(file)).toContain(`| [6 pt after] ${FELL} ¶`);
    expect(read(file)).toMatch(/\[12 pt before · line 1\.5 · centered\] Twelve keepers/u);
  });

  it("goes with the cells of a new row", async () => {
    const file = wordFile("hives.docx", table(HEAD, [ASKED, cell(para(FELL))]));
    await saved(
      file,
      /^(.*Swarms fell.*)$/mu,
      `$1\n| [3 pt after] What next? | [6 pt after] New queens. ¶ Fewer hives. |`,
    );
    const now = spaces(file);
    expect(now["What next?"]).toBe('w:after="60"');
    expect(now["New queens."]).toBe('w:after="120"');
    expect(now[FELL]).toBe("-");
  });

  it("changes with its word", async () => {
    const spaced = '<w:spacing w:after="120"/>';
    const file = wordFile(
      "hives.docx",
      table(HEAD, [ASKED, cell(para(FELL, spaced), para(HELP))]),
    );
    await saved(file, "[6 pt after]", "[4 pt after]");
    expect(spaces(file)[FELL]).toBe('w:after="80"');
  });
});

describe("a space the cells of a table share", () => {
  const spaced = '<w:spacing w:after="80"/>';
  it("is its ⟦table⟧ line's word, on no cell's line", async () => {
    const one = (words: string): string => cell(para(words, spaced));
    const file = wordFile(
      "hives.docx",
      table([one("Question"), one("Answer")], [one("What changed?"), one(FELL)]),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(read(file)).toContain("cells 4 pt after");
    expect(read(file)).not.toContain("[4 pt after]");
  });

  it("shows on none where most of a larger table's cells have it", async () => {
    const rows = [...Array(9).keys()].map((k) => [
      cell(para(`Hive ${k + 1}`, spaced)),
      cell(para(`Row ${k + 1}`, spaced)),
    ]);
    const total = [cell(para("Total", '<w:spacing w:before="120"/>')), cell(para("9"))];
    const file = wordFile("hives.docx", table(HEAD, ...rows, total));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(read(file)).not.toContain("4 pt after");
    expect(read(file)).toContain("| [6 pt before] Total |");
  });
});
