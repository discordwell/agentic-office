// A new line meant as text that starts with words in [ ] is read as a paragraph style the document lacks. Its refusal
// says how to write the sign as text, \[, and the line it gives to write instead keeps every word, so writing that
// line saves the words with their brackets.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

it("a line written over an empty paragraph that starts with [words] is refused with the line that writes the sign as text, which then saves", async () => {
  const file = wordFile("Gate notes.docx", [p("Dear Mr Pelt"), "<w:p/>", p("The latch was oiled.")].join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) => lines.map((l) => (/^\{[0-9a-z]{6}\}$/u.test(l) ? "[gate code to follow]" : l)));
  const held = await runAo(["save", file], {});
  expect(held.text).toContain('the document has no paragraph style "gate code to follow"');
  expect(held.text).toContain('to write "[" as text, type \\[.');
  const instead = /^ {2}write instead: (.*)$/mu.exec(held.text)?.[1];
  expect(instead).toBe("\\[gate code to follow]");
  editBody(file, (lines) => lines.map((l) => (l === "[gate code to follow]" ? (instead ?? l) : l)));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(mainXml(file)).toContain("[gate code to follow]");
});

it("a new line that starts with [words] and goes on is refused with the line that writes the sign as text", async () => {
  const file = wordFile("Gate notes.docx", [p("Dear Mr Pelt"), p("The latch was oiled.")].join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.flatMap((l) => (l.endsWith("Dear Mr Pelt") ? [l, "[gate code] is on the post."] : [l])),
  );
  const held = await runAo(["save", file], {});
  expect(held.text).toContain('to write "[" as text, type \\[.');
  expect(/^ {2}write instead: (.*)$/mu.exec(held.text)?.[1]).toBe("\\[gate code] is on the post.");
});
