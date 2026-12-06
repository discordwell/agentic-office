// Refusals that name their cause: a save that takes out most of a file names the verb that makes a new one in its
// look, and a comment on words a line holds twice names both places. A new file's first save writes words into its
// only paragraph and the lines after it.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

describe("a new file's first save", () => {
  it.each([["like another file", true] as const, ["from the starter", false] as const])(
    "writes words into its only paragraph and lines after it, %s",
    async (_, like) => {
      const other = wordFile("Statement.docx", para("The statement's words."));
      const file = join(dirname(other), "Handout.docx");
      expect((await runAo(like ? ["new", file, "--like", other] : ["new", file], {})).exit).toBe(0);
      const body = join(`${file}.ao`, "body.md");
      const only = readFileSync(body, "utf8").split("\n")[0]?.trim() ?? "";
      writeFileSync(body, `${only} [Title] Staff handout\n# Dates\nTesting is in March.\n`);
      const saved = await runAo(["save", file], {});
      expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
      expect(mainXml(file)).toMatch(/Staff handout[\s\S]*Dates[\s\S]*Testing is in March\./u);
    },
  );

  it("writes headings, a list and tables with lines after each table", async () => {
    const file = join(dirname(wordFile("Statement.docx", para("Words."))), "Guide.docx");
    expect((await runAo(["new", file], {})).exit).toBe(0);
    const body = join(`${file}.ao`, "body.md");
    const only = readFileSync(body, "utf8").split("\n")[0]?.trim() ?? "";
    const lines = [
      `${only} [Arial 18 pt] **Staff guide**`,
      "# Dates",
      "| **When** | **Who** |",
      "| March | Office |",
      "# Roles",
      "| **Role** | **Time** |",
      "| Teachers | 1 hour |",
      "# Good to know",
      "- **Parents** are told.",
      "Source: the statement.",
    ];
    writeFileSync(body, `${lines.join("\n")}\n`);
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(mainXml(file)).toMatch(
      /Staff guide[\s\S]*Dates[\s\S]*<w:tbl\b[\s\S]*Roles[\s\S]*<w:tbl\b[\s\S]*Teachers[\s\S]*Good to know[\s\S]*Parents[\s\S]*Source: the statement\./u,
    );
  });
});

describe("refusals name their cause", () => {
  it("a save that takes out most of the body names the way to make a new document in its look", async () => {
    const paras = [...Array(10).keys()]
      .map((k) => para(`Section ${k + 1} of the statement.`))
      .join("");
    const file = wordFile("Statement.docx", paras);
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.filter((l) => !/Section (?:[3-9]|10) /u.test(l)));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain('ao new "<new>.docx" --like "Statement.docx"');
  });

  // Named as what it is, not as "A content control", which the scan reads every typed object as.
  it("a typed object a save cannot add is refused by the name of what it is", async () => {
    const file = wordFile("Memo.docx", `${para("One.")}${para("Two.")}`);
    await runAo(["open", file], {});
    editBody(file, inserted("One.", "⟦text box⟧"));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("⟦text box⟧ is not in the document here. A text box is not text");
    expect(saved.text).not.toContain("content control");
  });

  it("a comment on words its line holds twice is refused with both places and how to name one", async () => {
    const file = wordFile(
      "Memo.docx",
      `${para("The fee is due in March, and the late fee in April.")}${para("End.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, inserted("late fee", '↳ comment on "fee": Check the amount.'));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/"fee" is in this line 2 times/u);
    expect(saved.text).toMatch(/comment on "[^"]*fee[^"]*"/u);
    expect(bodyLines(file).join("\n")).toContain("Check the amount.");
  });
});
