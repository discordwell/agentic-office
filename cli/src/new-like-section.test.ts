// A new Word file made like another has that file's last section's page set-up, header and footer: also a header the
// section takes from the one before it, and where that set-up holds a tracked change, whose author does not go along.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

const page = (w: number, h: number): string =>
  `<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`;
const p = (words: string): string => `<w:p><w:r><w:t xml:space="preserve">${words}</w:t></w:r></w:p>`;
const story = (id: string, kind: StoryPart["kind"], words: string): StoryPart => ({
  id,
  kind,
  file: `${id}.xml`,
  blocks: p(words),
});
const ref = (id: string, kind: StoryPart["kind"], type = "default"): string =>
  `<w:${kind}Reference w:type="${type}" r:id="${id}"/>`;

async function madeLike(body: string, parts: readonly StoryPart[]): Promise<{ file: string; exit: number; text: string }> {
  const source = wordFileWithParts("Ledge survey.docx", body, parts);
  const file = join(dirname(source), "Page.docx");
  return { file, ...(await runAo(["new", file, "--like", source], {})) };
}
const linesOf = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8")
    .split("\n")
    .flatMap((l) => /^\{\w+\} (\[.*)$/u.exec(l)?.[1] ?? []);

it("shows the header the last section takes from the first, and its own footer", async () => {
  const made = await madeLike(
    [
      p("The cover."),
      `<w:p><w:pPr><w:sectPr>${ref("head", "header")}${ref("low", "footer")}${page(11906, 16838)}</w:sectPr></w:pPr></w:p>`,
      p("The survey."),
      `<w:sectPr>${ref("foot", "footer")}${page(16838, 11906)}</w:sectPr>`,
    ].join(""),
    [
      story("head", "header", "Bird office"),
      story("low", "footer", "Cover"),
      story("foot", "footer", "Sheet of counts"),
    ],
  );
  expect(made.exit, made.text).toBe(0);
  expect(linesOf(made.file)).toEqual([
    "[section 1 · header] Bird office",
    "[section 1 · footer] Sheet of counts",
  ]);
});

it("is made from a file whose last section has a tracked change of its set-up, with the set-up as it reads now", async () => {
  const change = `<w:sectPrChange w:id="41" w:author="Sorrel Ackley" w:date="2021-05-06T10:00:00Z"><w:sectPr>${page(11906, 16838)}</w:sectPr></w:sectPrChange>`;
  const made = await madeLike(`${p("The survey.")}<w:sectPr>${page(16838, 11906)}${change}</w:sectPr>`, []);
  expect(made.exit, made.text).toBe(0);
  const main = mainXml(made.file);
  expect(main).toContain('<w:pgSz w:w="16838" w:h="11906"/>');
  expect(main).not.toMatch(/Sorrel Ackley|sectPrChange/u);
});
