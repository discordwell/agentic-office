// A form's box of two paragraphs, the second with a comment, emptied or filled anew in a save that takes the comment's ↳
// line out too: the second paragraph goes whole, as it does without the comment, and no blank line is left in the box.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (...paras: string[]): string =>
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc></w:tr>`;
const FORM = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>${cell(p("Say what the weir is for."))}${cell(p("It holds the pond."), p("Two wardens keep it."))}</w:tbl>${p("End of form.")}`;

const body = (file: string): string => join(`${file}.ao`, "body.md");
async function edit(file: string, change: (text: string) => string): Promise<string> {
  const text = readFileSync(body(file), "utf8");
  const next = change(text);
  expect(next).not.toBe(text);
  writeFileSync(body(file), next);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
/** The words of each paragraph in the box. */
const box = (file: string): string[] =>
  [...(mainXml(file).split("</w:tc>")[1] ?? "").matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>|<w:p\/>/gu)].map(([x]) =>
    [...x.matchAll(/<w:t[^>]*>([^<]*)</gu)].map((m) => m[1]).join(""),
  );

it.each([
  ["emptied", "|  |", ""],
  ["given one new line", "| It turns the stone saw. |", "It turns the stone saw."],
])("is one paragraph once %s with its comment deleted", async (_, now, words) => {
  const file = wordFile("Weir form.docx", FORM);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  await edit(file, (t) => t.replace(/^.*Two wardens keep it\. \|$/mu, '$&\n  ↳ comment on "Two wardens": Which two?'));
  expect(mainXml(file)).toContain("w:commentRangeStart");
  const said = await edit(file, (t) =>
    t.replace(/^(\{\w{6}\}) \| It holds the pond\..*\n {2}↳ comment .*$/mu, `$1 ${now}`),
  );
  expect(box(file)).toEqual([words]);
  expect(said).not.toContain("empty paragraph kept");
  expect(mainXml(file)).not.toContain("w:commentR");
});
