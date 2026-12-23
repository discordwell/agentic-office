// A comment whose paragraph and mark name styles that the file does not define, as python-docx writes them: a reply is
// written in the same names, so that the comment it answers looks as it did.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const SAID = `<w:comment w:id="0" w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z" w:initials="IT"><w:p><w:pPr><w:pStyle w:val="CommentText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>${r("Which skip?")}</w:p></w:comment>`;

it("a reply to a comment in styles the file does not define is saved", async () => {
  const file = wordFile("Yard.docx", `<w:p><w:commentRangeStart w:id="0"/>${r("Rubbish goes to the skip.")}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`);
  withComments(file, SAID);
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.flatMap((l) => (l.includes("↳ comment #1") ? [l, "    ↳ reply #1: The one by the gate."] : [l])));
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  const comments = mainXml(file, "/word/comments.xml");
  expect(comments).toContain(SAID.slice(SAID.indexOf("<w:pPr>"), SAID.indexOf("</w:p>")));
  expect(comments).toContain("The one by the gate.");
});
