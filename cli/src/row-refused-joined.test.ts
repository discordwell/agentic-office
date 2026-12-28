// A row whose lines are taken out while the save refuses that, for what the row holds, stays. The cells joined down
// past it stay joined then: the save once took them apart beside the refusal, and counted no change.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (content: string, pr = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/>${pr}</w:tcPr>${content}</w:tc>`;
const lofts = (held: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${[
    [cell(para("Loft")), cell(para("Use"))],
    [cell(para("Upper loft"), '<w:vMerge w:val="restart"/>'), cell(para("Sails"))],
    [cell("<w:p/>", "<w:vMerge/>"), cell(held)],
    [cell(para("Shed")), cell(para("Nets"))],
  ]
    .map((cells) => `<w:tr>${cells.join("")}</w:tr>`)
    .join("")}</w:tbl>`;
const pending = `<w:p>${run("Oars ")}<w:ins w:id="81" w:author="Ines Ode" w:date="2026-05-04T09:00:00Z">${run("dry")}</w:ins></w:p>`;
const boxed = `<w:p>${boxRun(para("In the porch"))}${run("Oars dry")}</w:p>`;

for (const [name, file, path] of [
  ["a colleague's pending words", () => wordFile("Lofts.docx", para("Lofts") + lofts(pending) + para("Keys hang in the porch.")), "body.md"],
  ["a text box", () => wordFile("Lofts.docx", para("Lofts") + lofts(boxed) + para("Keys hang in the porch.")), "body.md"],
  ["a colleague's pending words, in a page header", () => wordFile("Lofts.docx", para("Keys hang in the porch."), lofts(pending) + para("Heron Rowers")), "header-footer.md"],
] as const)
  it(`cells stay joined past a row that is refused for ${name}`, async () => {
    const doc = file();
    const was = readFileSync(doc);
    expect((await runAo(["open", doc], {})).exit).toBe(0);
    const at = join(`${doc}.ao`, path);
    const text = readFileSync(at, "utf8");
    const lines = text.split("\n");
    const row = lines.findIndex((l) => l.includes("Oars"));
    expect(row).toBeGreaterThan(0);
    lines.splice(row, lines[row + 1]?.includes("↳") === true ? 2 : 1);
    writeFileSync(at, lines.join("\n"));
    const out = await runAo(["save", doc], {});
    expect(out.exit).toBe(1);
    expect(out.text).toContain("Not saved: nothing was written");
    expect(readFileSync(doc).equals(was)).toBe(true);
  });

it("a row without such goes, and the cells past it are joined no more", async () => {
  const doc = wordFile("Lofts.docx", para("Lofts") + lofts(para("Oars dry")) + para("Keys hang in the porch."));
  expect((await runAo(["open", doc], {})).exit).toBe(0);
  editBody(doc, (lines) => lines.filter((l) => !l.includes("Oars")));
  const out = await runAo(["save", doc], {});
  expect(out.exit, out.text).toBe(0);
  expect(bodyLines(doc).filter((l) => l.startsWith("|") || /^\{\w+\} \|/u.test(l)).join("\n")).not.toContain("Oars");
});
