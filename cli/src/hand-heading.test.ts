// A line made by hand to look like a heading, with its own bold and spacing where the document's headings use a
// heading style, is said, since readers that list headings miss it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const DOC = [
  heading("What changes"),
  para("The rota moves to Mondays from the first week of term."),
  heading("Who to ask"),
  para("The office answers questions on weekdays."),
].join("");

async function saved(...lines: string[]): Promise<string> {
  const file = wordFile("Notice.docx", DOC);
  await runAo(["open", file], {});
  editBody(file, inserted("on weekdays", ...lines));
  const s = await runAo(["save", file], {});
  expect(s.exit).toBe(0);
  return s.text;
}

describe("a line made by hand to look like a heading", () => {
  it("is said once, with the heading style the document uses", async () => {
    const text = await saved(
      "[centered · 10 pt after] **Questions about the rota**",
      "Call the office.",
    );
    expect(text).toMatch(/Made to look like a heading by hand: body\.md line \d+\./u);
    expect(text).toContain(
      "will not see it: this document's headings use Heading 1, written as a # line.",
    );
  });

  it("is not said of bold words in a sentence, or of a bold line with no spacing of its own", async () => {
    const text = await saved(
      "**Note:** the rota starts on the first Monday.",
      "**Questions about the rota**",
    );
    expect(text).not.toContain("Made to look like");
  });
});
