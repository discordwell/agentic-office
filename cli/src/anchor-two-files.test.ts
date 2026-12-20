// An anchor written on lines of two body files is refused with each line named by its file, as a line number alone
// names a line of the file the refusal is on.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const words = (k: number): string =>
  `Entry ${k} of the log says which boat went out on the morning tide, and who took the tiller.`;
/** Two parts of 80 paragraphs each, past one body file's size. */
const parts = [1, 2]
  .map((s) =>
    [heading(`Part ${s}`), ...[...Array(80).keys()].map((k) => para(words(s * 100 + k)))].join(""),
  )
  .join("");

describe("an anchor on lines of two body files", () => {
  it("is refused naming both files", async () => {
    const file = wordFile("Tide log.docx", parts);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const files = bodyFiles(file);
    expect(files.length).toBeGreaterThan(1);
    const [first, last] = [files[0] ?? "", files.at(-1) ?? ""];
    const lastPath = join(`${file}.ao`, last);
    const line = readFileSync(lastPath, "utf8")
      .split("\n")
      .find((l) => l.includes("Entry 205 "));
    expect(line).toBeDefined();
    const firstPath = join(`${file}.ao`, first);
    writeFileSync(firstPath, `${line ?? ""}\n${readFileSync(firstPath, "utf8")}`);
    const out = await runAo(["save", file], {});
    expect(out.text).toMatch(new RegExp(`stands on ${first} line 1 and ${last} line \\d+\\.`, "u"));
  });
});
