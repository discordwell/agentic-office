// "1. … ¶ 2. … ¶ 3. …" typed in one cell of a table the file has is one list from 1, and "- … ¶ - …" one bulleted
// list: the first paragraph, which the cell had, kept its number as typed words beside a new list from 2, and the
// bullets after the first came out as plain paragraphs.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (words: string): string =>
  words === "" ? "<w:p/>" : `<w:p><w:r><w:t xml:space="preserve">${words}</w:t></w:r></w:p>`;
const cell = (...words: readonly string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${words.map(para).join("")}</w:tc>`;
/** A table of a question and its answer, whose cell holds `answer`, a paragraph each. */
const asked = (...answer: readonly string[]): string =>
  wordFile(
    "orchard.docx",
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell("Question")}${cell("Answer")}</w:tr><w:tr>${cell("Aims")}${cell(...answer)}</w:tr></w:tbl>${para("End.")}`,
  );

/** The answer's cell written as `now` gives it from what it reads, and saved: the receipt. */
async function answered(file: string, now: (was: string) => string, ...flags: string[]) {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const md = join(`${file}.ao`, "body.md");
  const had = readFileSync(md, "utf8");
  const next = had.replace(/^(.*\| Aims \| )(.*)\|$/mu, (_, lead, was) => `${lead}${now(was)} |`);
  expect(next).not.toBe(had);
  writeFileSync(md, next);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

/** The answer's paragraphs in the file: each one's words, after the number of its list, "-" for none. */
function saved(file: string): string[] {
  const last = mainXml(file).split("<w:tc>").at(-1)?.split("</w:tc>")[0] ?? "";
  return [...last.matchAll(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/gu)].map(([p]) => {
    const words = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
    return `${/<w:numId w:val="(\d+)"/u.exec(p.replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/gu, ""))?.[1] ?? "-"} ${words}`;
  });
}
/** The answer as body.md reads it now, without anchors. */
const read = (file: string): string =>
  (/\| Aims \| (.*) \|$/mu.exec(readFileSync(join(`${file}.ao`, "body.md"), "utf8"))?.[1] ?? "").replace(
    /\{[0-9a-z]{6}\} /gu,
    "",
  );
const listIn = (file: string): string => saved(file)[0]?.split(" ")[0] ?? "";

const THREE = "1. Prune in March. ¶ 2. Pick in autumn. ¶ 3. Store in the dry.";
const ONE_LIST = "- ⟨1.⟩ Prune in March. ¶ - ⟨2.⟩ Pick in autumn. ¶ - ⟨3.⟩ Store in the dry.";

describe("a list typed in one cell of a table the file has", () => {
  for (const flags of [[], ["--track"]])
    for (const answer of ["", "To be written."])
      it(`is one numbered list from 1, ${answer === "" ? "in an empty cell" : "over its words"}${flags.length > 0 ? ", tracked" : ""}`, async () => {
        const file = asked(answer);
        await answered(file, () => THREE, ...flags);
        expect(read(file)).toBe(ONE_LIST);
        const list = listIn(file);
        expect(list).toMatch(/^\d+$/u);
        expect(saved(file).map((p) => p.split(" ")[0])).toEqual([list, list, list]);
      });

  it("goes on from the number its first paragraph is typed with", async () => {
    const file = asked("");
    await answered(file, () => "4. Prune in March. ¶ 5. Pick in autumn.");
    expect(read(file)).toBe("- ⟨4.⟩ Prune in March. ¶ - ⟨5.⟩ Pick in autumn.");
  });

  it("is one list where the cell had every paragraph and each is numbered", async () => {
    const file = asked("Prune in March.", "Pick in autumn.", "Store in the dry.");
    await answered(file, (was) => {
      let n = 0;
      return was
        .trim()
        .split(" ¶ ")
        .map((p) => p.replace(/^(\{\w+\} )?/u, (id) => `${id}${++n}. `))
        .join(" ¶ ");
    });
    expect(read(file)).toBe(ONE_LIST);
  });

  it("is one bulleted list, every item with its bullet", async () => {
    const file = asked("");
    await answered(file, () => "- Prune in March. ¶ - Pick in autumn. ¶ - Store in the dry.");
    const list = listIn(file);
    expect(list).toMatch(/^\d+$/u);
    expect(saved(file)).toEqual([
      `${list} Prune in March.`,
      `${list} Pick in autumn.`,
      `${list} Store in the dry.`,
    ]);
  });
});

describe("a number typed in a cell that numbers no list", () => {
  it("stays the words of a cell of one paragraph", async () => {
    const file = asked("");
    await answered(file, () => "1. Prune in March.");
    expect(saved(file)).toEqual(["- 1. Prune in March."]);
  });

  it("is typed as the paragraph before it, which the file numbers by hand, is", async () => {
    const file = asked("1. Prune in March.");
    await answered(file, (was) => `${was.trim()} ¶ 2. Pick in autumn.`);
    expect(saved(file)).toEqual(["- 1. Prune in March.", "- 2. Pick in autumn."]);
  });
});
