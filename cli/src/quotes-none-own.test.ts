// A save writes typed straight quotes curly as Word's AutoFormat types them, each kind as the document's own text has
// it; a document with none of a kind has nothing to follow, and the receipt says the save typed them as Word does. A
// comment's or a reply's words are no text of the document: with nothing to follow they stay as typed, and where they
// follow the document's quotes the receipt says so.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LINE = `The otters' den is by the "old" burrow.`;
const CURLED = "The otters’ den is by the “old” burrow.";

const curlyNotes = (receipt: string): string[] =>
  receipt.split("\n").filter((l) => l.includes("written curly"));
const before = (end: string, added: string) => (ls: string[]) =>
  ls.flatMap((l) => (l.includes(end) ? [added, l] : [l]));

it("a new file with no quotes of its own types them as Word does and says so", async () => {
  const file = written("Otter survey.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, before("⟦end of", LINE));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  expect(mainXml(file)).toContain(CURLED);
  const notes = curlyNotes(saved.text);
  expect(notes).toHaveLength(1);
  expect(notes[0]).not.toContain("as the document has them");
  expect(notes[0]).toContain("as Word types them where the document had none of that kind");
});

it("a file whose own quotes are curly types new ones as it has them", async () => {
  const file = wordFile(
    "Burrow count.docx",
    `<w:p><w:r><w:t xml:space="preserve">The burrow’s “spring” count.</w:t></w:r></w:p>`,
  );
  await runAo(["open", file], {});
  editBody(file, (ls) => [...ls, LINE]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  expect(mainXml(file)).toContain(CURLED);
  const notes = curlyNotes(saved.text);
  expect(notes).toHaveLength(1);
  expect(notes[0]).toContain("as the document has them");
  expect(notes[0]).not.toContain("as Word types them");
});

/** One line with a comment of Isolde's on its first word, opened, with a reply and a comment of the agent's added. */
async function answered(line: string): Promise<{ said: string[]; words: string }> {
  const file = wordFile(
    "Burrow count.docx",
    `<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Twelve</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> ${line}</w:t></w:r></w:p>`,
  );
  withComments(
    file,
    '<w:comment w:id="1" w:author="Isolde Varnham" w:date="2026-12-04T11:00:00Z"><w:p w14:paraId="0A000001"><w:r><w:t>Is it twelve?</w:t></w:r></w:p></w:comment>',
  );
  await runAo(["open", file], {});
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.includes("↳ comment #1")
        ? [l, `  ↳ reply #1: Isolde's "last" count.`, `  ↳ comment on "burrows": The warden's "own" word.`]
        : [l],
    ),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return { said: curlyNotes(saved.text), words: mainXml(file, "/word/comments.xml") };
}

it("a reply and a comment keep the quotes typed where the document has none of its own", async () => {
  const { said, words } = await answered("otters live in the burrows.");
  expect(words).toContain(`Isolde's "last" count.`);
  expect(words).toContain(`The warden's "own" word.`);
  expect(said).toEqual([]);
});

it("a reply and a comment follow the document's own curly quotes, and the receipt says so", async () => {
  const { said, words } = await answered("otters’ young live in the “old” burrows.");
  expect(words).toContain("Isolde’s “last” count.");
  expect(words).toContain("The warden’s “own” word.");
  expect(said).toHaveLength(1);
  expect(said[0]).toContain("as the document has them");
});
