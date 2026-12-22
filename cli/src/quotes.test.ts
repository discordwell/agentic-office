// Typed text in the document's quotes: curly apostrophes and quotes as Word types them, not the straight ones of
// pasted text. A save writes a straight quote of new words as Word's AutoFormat does, each kind as the file's own text
// has it, and its receipt says so once.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string, look = ""): string =>
  `<w:p><w:r>${look}<w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const cell = (t: string): string => `<w:tc>${para(t)}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("Venue")}${cell("People")}</w:tr><w:tr>${cell("Elm Ford")}${cell("184")}</w:tr></w:tbl>`;
const MONO = '<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr>';

const ENTITIES: Readonly<Record<string, string>> = {
  "&quot;": '"',
  "&apos;": "'",
  "&amp;": "&",
  "&lt;": "<",
  "&gt;": ">",
};
/** Each paragraph's text in a part of the saved file. */
const paragraphs = (file: string, part?: string): string[] =>
  [...mainXml(file, part).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map((p) =>
    [...p[0].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)]
      .map((t) => (t[1] ?? "").replace(/&\w+;/gu, (e) => ENTITIES[e] ?? e))
      .join(""),
  );
const curlyNotes = (receipt: string): string[] =>
  receipt.split("\n").filter((l) => l.includes("written curly"));
const rewrite =
  (from: string, to: string) =>
  (ls: string[]): string[] =>
    ls.map((l) => (l.endsWith(from) ? `${l.slice(0, -from.length)}${to}` : l));

describe("a save types new words' quotes as the document has them", () => {
  it("writes straight quotes curly where the file's own are, opening and closing as Word types them", async () => {
    const file = wordFile(
      "Report.docx",
      `${para("The Guild’s “winter” programme.")}${para("Notes.")}${TABLE}${para("End.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, rewrite("Notes.", `Notes: Kemal's "first" draft, from 'the email'.`));
    editBody(file, inserted("Notes:", `St Osric's Hall said "yes" ("twice").`));
    editBody(file, inserted("| Elm Ford |", `| St Osric's | "412" |`));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(paragraphs(file)).toEqual(
      expect.arrayContaining([
        "The Guild’s “winter” programme.",
        "Notes: Kemal’s “first” draft, from ‘the email’.",
        "St Osric’s Hall said “yes” (“twice”).",
        "St Osric’s",
        "“412”",
      ]),
    );
    expect(curlyNotes(saved.text)).toHaveLength(1);
  });

  it("keeps the quotes typed in a file whose own text uses straight ones", async () => {
    const file = wordFile(
      "Plain.docx",
      `${para(`The Guild's "winter" programme.`)}${para("Notes.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, rewrite("Notes.", `Notes: Kemal's "first" draft.`));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(paragraphs(file)).toContain(`Notes: Kemal's "first" draft.`);
    expect(curlyNotes(saved.text)).toEqual([]);
  });

  it("follows each kind on its own: curly double quotes beside straight apostrophes", async () => {
    const file = wordFile(
      "Terms.docx",
      `${para("The “Agreement” is the Provider's.")}${para("Notes.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, rewrite("Notes.", `The "Client" is the Owner's agent.`));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(paragraphs(file)).toContain(`The “Client” is the Owner's agent.`);
  });

  it("keeps the characters typed in a monospace line, in a comment's quoted words, and in a line changed only in its quotes", async () => {
    const file = wordFile(
      "Guide.docx",
      `${para("Run the “setup” step.")}${para("x = 1", MONO)}${para("Ends.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, rewrite("x = 1", `x = 'a'`));
    editBody(file, inserted("setup", `↳ comment on "setup": It's the "first" step.`));
    editBody(file, rewrite("Ends.", `It "ends" here.`));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(paragraphs(file)).toEqual(expect.arrayContaining(["x = 'a'", "It “ends” here."]));
    expect(paragraphs(file, "/word/comments.xml").join("")).toContain("It’s the “first” step.");
    editBody(file, rewrite("It “ends” here.", `It "ends" here.`));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(paragraphs(file)).toContain(`It "ends" here.`);
  });
});

describe("words of code in a line of prose", () => {
  it.each([
    ['Set GATE="4471" and say "done".', 'Set GATE="4471" and say “done”.'],
    ["Set gate = 'north' before the keeper's round.", "Set gate = 'north' before the keeper’s round."],
    ['Type =IF(A1="yes","in","out") in the "Tally" cell.', 'Type =IF(A1="yes","in","out") in the “Tally” cell.'],
    ['It prints {"tree": "pear"} as "one line".', 'It prints {"tree": "pear"} as “one line”.'],
    ['The keeper(s) said "no" (see "Plans").', "The keeper(s) said “no” (see “Plans”)."],
  ])("keep their straight quotes: %s", async (typed, held) => {
    const file = wordFile("Gate log.docx", para("The gate is shut at dusk."));
    await runAo(["open", file], {});
    editBody(file, inserted("shut at dusk", typed));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(file)).toContain(`<w:t xml:space="preserve">${held}</w:t>`);
  });
});
