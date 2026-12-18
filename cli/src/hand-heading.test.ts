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

  it("is not said of bold spaced lines that share their look, nor of one with no text after it", async () => {
    const runOf = await saved(
      "[6 pt after] **Monday**",
      "[6 pt after] **Tuesday**",
      "[6 pt after] **Wednesday**",
    );
    const last = await saved("[centered · 10 pt after] **Questions about the rota**");
    expect([runOf, last].filter((t) => t.includes("Made to look like"))).toEqual([]);
  });
});

/** A note line as a running order sets it: a time, a tab, the note, under a hanging indent with a tab stop. */
const note = (time: string, words: string): string =>
  `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="1134"/></w:tabs><w:spacing w:after="80"/><w:ind w:left="1134" w:hanging="1134"/></w:pPr><w:r><w:t>${time}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t xml:space="preserve">${words}</w:t></w:r></w:p>`;

it("a note line whose words alone change, its indent and spacing those of the notes around it, is no heading", async () => {
  const file = wordFile(
    "Running order.docx",
    [
      heading("Chair's notes"),
      note(
        "10.00",
        "Welcome everyone, cover the fire exits, and ask delegates to sign the attendance sheet.",
      ),
      note("10.50", "Give the speaker a five-minute warning."),
      note(
        "11.25",
        "Announce the break, and send the first workshop's delegates to the seminar rooms.",
      ),
    ].join(""),
  );
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.map((l) => l.replace("10.50", "10.55")));
  const s = await runAo(["save", file], {});
  expect({ exit: s.exit, said: s.text.includes("Made to look like") }, s.text).toEqual({
    exit: 0,
    said: false,
  });
});
