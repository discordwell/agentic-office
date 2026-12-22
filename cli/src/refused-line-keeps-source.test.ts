// A line refused where it was moved to, with the {anchor} of the paragraph it was: that paragraph stays in the file
// until the line is saved, so no words leave the document, however few they are.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (...texts: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${texts.map(p).join("")}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell("Attic")}${cell("Brass")}</w:tr><w:tr>${cell("Cellar", "Mind the step.")}${cell("Iron")}</w:tr></w:tbl>`;
const BODY = p("Dues") + p("The hall opens at nine.") + TABLE + p("Bring your own cup.");
const words = (file: string, part?: string): string[] =>
  [...mainXml(file, part).matchAll(/<w:p>[\s\S]*?<\/w:p>/gu)].map((m) => m[0].replace(/<[^>]*>/gu, ""));
const WORDS = ["Dues", "The hall opens at nine.", "Attic", "Brass", "Cellar", "Mind the step.", "Iron"];
const [HEAD, PLACE] = ["/word/header1.xml", "[section 1 · header] "];

/**
 * The line or the cell's paragraph that holds `text`, cut out of body.md, its row's line too with `row`, and written as
 * header-footer.md's last line.
 */
function toHeader(file: string, text: string, row: boolean): string {
  let line = "";
  editBody(file, (ls) =>
    ls.flatMap((l) => {
      if (!l.includes(text)) return [l];
      const part = / ¶ (\{\w+\} [^|]*?) \|/u.exec(l);
      line = part?.[1] ?? l;
      return part === null || row ? [] : [l.replace(` ¶ ${line}`, "")];
    }),
  );
  const head = join(`${file}.ao`, "header-footer.md");
  writeFileSync(head, `${readFileSync(head, "utf8").trimEnd()}\n${line}\n`);
  return head;
}

describe("a line refused in another file of the folder", () => {
  it.each([
    ["a line of one word", "Dues", ["Dues"]],
    ["a paragraph of a cell", "Mind the step.", ["Mind the step."]],
    ["one of a row taken out", "Mind the step.", ["Cellar", "Mind the step.", "Iron"]],
  ])("keeps the paragraph its anchor names until it is saved: %s", async (_, text, goes) => {
    const file = wordFile("Hall.docx", BODY, p("Page head"));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const head = toHeader(file, text, goes.length > 1);
    editBody(file, (ls) => ls.map((l) => l.replace("own cup", "best cup")));
    const first = await runAo(["save", file], {});
    expect(first.exit).toBe(1);
    expect(words(file)).toEqual([...WORDS, "Bring your best cup."]);
    expect(first.text).toMatch(
      /\{\w{6}\} is a paragraph of body\.md, and a save moves none to another file: write this line with \[section 1 · header\] and no anchor\./u,
    );
    expect(first.text).toContain(`write instead: [section 1 · header] ${text}`);
    // The folder is as the agent left it. Without its anchor the line is refused for its style, and still not lost.
    const typed = readFileSync(head, "utf8");
    writeFileSync(head, typed.replace(new RegExp(`^\\{\\w+\\} (?=${text})`, "mu"), "[Quay Notice] "));
    const second = await runAo(["save", file], {});
    expect(second.text).toContain("[Quay Notice] is no word a header's or footer's line takes");
    expect(words(file)).toEqual([...WORDS, "Bring your best cup."]);
    // Once the line can be saved, its paragraph goes, though the agent took it out two saves before.
    expect(bodyLines(file).join("\n")).not.toContain(text);
    writeFileSync(head, readFileSync(head, "utf8").replace(new RegExp(`^\\[Quay Notice\\] (?=${text})`, "mu"), PLACE));
    const third = await runAo(["save", file], {});
    expect(third.exit, third.text).toBe(0);
    expect(words(file, HEAD)).toEqual(["Page head", text]);
    expect(words(file)).toEqual([...WORDS.filter((w) => !goes.includes(w)), "Bring your best cup."]);
  });
});
