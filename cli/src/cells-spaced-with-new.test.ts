// [cells 6 pt after] on a table's line spaces every cell's paragraphs, those the same save adds with them, and stands
// in one save with a cell paragraph's own words and with a deletion in the table. A paragraph the save added kept the
// space of the one it was made from, and the table's line was held back beside a cell's own words.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const SPACE = '<w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>';
const para = (words: string): string =>
  `<w:p>${SPACE}<w:r><w:t xml:space="preserve">${words}</w:t></w:r></w:p>`;
const row = (...cells: readonly string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const FELL = "Swarms fell by a third.";
const WROTE = "Twelve keepers wrote.";
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${row("Question", "Answer")}${row("What changed?", FELL)}${row("What helped?", "nothing")}</w:tbl><w:p><w:r><w:t>After the table.</w:t></w:r></w:p>`;

const read = (file: string): string => readFileSync(join(`${file}.ao`, "body.md"), "utf8");
/** The table with [cells 6 pt after] on its line and each of `edits` in its body.md, saved: the file, the receipt. */
async function spaced(edits: readonly (readonly [string | RegExp, string])[], flags: string[]) {
  const file = wordFile("hives.docx", TABLE);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  let body = read(file);
  for (const [from, to] of [[/\] ⟦table/u, " · cells 6 pt after] ⟦table"] as const, ...edits]) {
    const next = body.replace(from, to);
    expect(next, body).not.toBe(body);
    body = next;
  }
  writeFileSync(join(`${file}.ao`, "body.md"), body);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return { file, text: out.text };
}
/** Each paragraph's words with the space after it states now, in points, null where it states none. */
function after(file: string): Record<string, number | null> {
  const paras = mainXml(file).match(/<w:p(?: [^>]*)?>(?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu) ?? [];
  return Object.fromEntries(
    paras.map((p) => {
      const now = p.replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/gu, "");
      const words = [...now.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
      const space = /<w:spacing [^>]*w:after="(\d+)"/u.exec(now)?.[1];
      return [words, space === undefined ? null : Number(space) / 20];
    }),
  );
}
const HAD = {
  Question: 6,
  Answer: 6,
  "What changed?": 6,
  [FELL]: 6,
  "What helped?": 6,
  nothing: 6,
  "After the table.": null,
};

for (const flags of [[], ["--track"]])
  describe(`a table's space after${flags.length > 0 ? ", tracked" : ""}`, () => {
    it("reaches a paragraph the save adds in a cell, and its result line says so", async () => {
      const { file, text } = await spaced([[`${FELL} |`, `${FELL} ¶ ${WROTE} |`]], flags);
      expect(after(file)).toEqual({ ...HAD, [WROTE]: 6 });
      expect(text).toContain(`new line "${WROTE}"`);
      expect(text).not.toContain("0 pt after");
    });

    it("reaches the list items the save adds in a cell", async () => {
      const { file } = await spaced([[`${FELL} |`, `${FELL} ¶ - Two schools ¶ - One shop |`]], flags);
      expect(after(file)).toEqual({ ...HAD, "Two schools": 6, "One shop": 6 });
    });

    it("reaches every paragraph of a row the save adds", async () => {
      const { file } = await spaced(
        [[/^(.*\| nothing \|)$/mu, `$1\n| What next? | New queens. ¶ Fewer hives. |`]],
        flags,
      );
      expect(after(file)).toEqual({
        ...HAD,
        "What next?": 6,
        "New queens.": 6,
        "Fewer hives.": 6,
      });
    });

    it("gives way to a cell paragraph's own space, on one the file has and on one the save adds", async () => {
      const { file } = await spaced(
        [
          [`| ${FELL} |`, `| [12 pt after] ${FELL} |`],
          ["| nothing |", `| nothing ¶ [3 pt after] ${WROTE} |`],
        ],
        flags,
      );
      expect(after(file)).toEqual({ ...HAD, [FELL]: 12, [WROTE]: 3 });
    });

    it("stands beside a cell paragraph's other words", async () => {
      const { file } = await spaced([[`| ${FELL} |`, `| [centered] ${FELL} |`]], flags);
      expect(after(file)).toEqual(HAD);
      expect(mainXml(file)).toContain('<w:jc w:val="center"/>');
    });
  });

describe("a table's space after, in a direct save", () => {
  it("reaches a column the save adds", async () => {
    const { file } = await spaced(
      [
        ["| Answer |", "| Answer | Source |"],
        [`${FELL} |`, `${FELL} | a letter |`],
        ["| nothing |", "| nothing | a call |"],
      ],
      [],
    );
    expect(after(file)).toEqual({ ...HAD, Source: 6, "a letter": 6, "a call": 6 });
  });

  it("goes with a row the save deletes", async () => {
    const { file } = await spaced([[/^.*What helped\?.*\n/mu, ""]], []);
    const { "What helped?": _, nothing: __, ...left } = HAD;
    expect(after(file)).toEqual(left);
  });
});
