// A Word file made in the look of one that begins with its title, and that has none: ao new says that the model has one.
import { basename, dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const title = (words: string): string => `<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>${words}</w:t></w:r></w:p>`;
const model = (header?: string): string => wordFile("Warden's report 2030.docx", title("Warden's report 2030") + para("For the spring meeting on Thursday 7 March 2030") + para("The hedge is laid."), header);
const report = (start: string, header?: string): string => wordFile("Warden's report 2031.docx", start + para("For the spring meeting on Thursday 6 March 2031") + para("The pond is dug."), header);

describe("a file with no title in the look of one with a title", () => {
  it("is made with a word about the title of its model, and one of a model with none is not", async () => {
    const from = model();
    const made = await runAo(["new", join(dirname(from), "Report 2031.docx"), "--like", from], {});
    expect(made.exit, made.text).toBe(0);
    expect(made.text).toContain(`${basename(from)} begins with its title, "Warden's report 2030", in the style Title: begin this file's body.md with its own, \`[Title] Words\`.`);
    const plain = report("");
    expect((await runAo(["new", join(dirname(plain), "Report 2032.docx"), "--like", plain], {})).text).not.toContain("begins with its title");
  });
});
