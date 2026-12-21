// A save writes typed straight quotes curly as Word's AutoFormat types them, each kind as the document's own text has
// it; a document with none of a kind has nothing to follow, and the receipt says the save typed them as Word does.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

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
