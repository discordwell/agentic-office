// A heading made a plain paragraph takes the style of the file's other plain lines, which name none in the file: a
// receipt calls that style new to the document only where no line had it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const plain = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** A file of `paragraphs` whose heading "Timed by the tide clerk" is made `line`, saved: the receipt. */
async function plainAgain(paragraphs: readonly string[], line: string): Promise<string> {
  const file = wordFile("Tides.docx", paragraphs.join(""));
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.map((l) => l.replace("# Timed by the tide clerk", line)));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  expect(bodyLines(file).some((l) => /^\{\w+\} Timed by the tide clerk$/u.test(l))).toBe(true);
  return saved.text;
}

describe("a heading made a plain line", () => {
  it("is not said to bring Normal to a file whose plain lines have it", async () => {
    const said = await plainAgain(
      [heading("Tides"), plain("Slack water is at noon."), heading("Timed by the tide clerk")],
      "Timed by the tide clerk",
    );
    expect(said).toContain("style set to Normal");
    expect(said).not.toContain("is new to this document");
  });

  it("is said to where every line was a heading", async () => {
    const said = await plainAgain(
      [heading("Tides"), heading("Timed by the tide clerk")],
      "[Normal] Timed by the tide clerk",
    );
    expect(said).toContain("Normal is new to this document");
  });
});
