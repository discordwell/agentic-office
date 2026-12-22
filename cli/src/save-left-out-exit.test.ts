// A save that leaves out an edit exits 1, though it refused no line: a ↳ line of the agent's own words that no save
// writes, beside a written change or alone, and a ↳ line taken out in a save that writes nothing else. A ↳ line taken
// out beside a written change is put back and said, and the save exits 0, since every word the agent typed is in.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

/** An open file of one line, in which a reviewer inserted "steel" under tracking. */
async function weirs(): Promise<string> {
  const file = wordFile(
    "Weir log.docx",
    `<w:p>${run("The weir holds nine ")}<w:ins w:id="7" w:author="Odo Pelt" w:date="2026-10-02T09:00:00Z">${run("steel ")}</w:ins>${run("boards in summer.")}</w:p>`,
  );
  await runAo(["open", file, "--author", "Wenna Coyle"], {});
  return file;
}
const saved = (file: string): ReturnType<typeof runAo> =>
  runAo(["save", file, "--author", "Wenna Coyle"], {});
const isPending = (l: string): boolean => /^ +↳ pending /u.test(l);

it("a pending change typed as a ↳ line writes nothing, and the save exits 1 with what to write", async () => {
  const file = await weirs();
  editBody(file, (ls) =>
    ls.flatMap((l) => (isPending(l) ? [l, '  ↳ pending deletion by Wenna Coyle: "nine"'] : [l])),
  );
  const out = await saved(file);
  expect(out.text).toContain("nothing was written");
  expect(out.text).toContain("edit the words of the line it is about in a tracked save");
  expect(out.exit).toBe(1);
});

it("a ↳ line in no form a save writes exits 1 beside a change that is written", async () => {
  const file = await weirs();
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      isPending(l) ? [l, "  ↳ answer to Odo: oak"] : [l.replace("in summer", "in spring")],
    ),
  );
  const out = await saved(file);
  expect(out.text).toContain('"summer" → "spring"');
  expect(out.text).toContain("a save does not write this ↳ line, so it is not saved");
  expect(out.exit).toBe(1);
});

it("a pending change's line taken out alone exits 1, and beside a written change exits 0", async () => {
  const file = await weirs();
  editBody(file, (ls) => ls.filter((l) => !isPending(l)));
  const alone = await saved(file);
  expect(alone.text).toContain("To accept the change, write ↳ accept");
  expect(alone.exit).toBe(1);
  editBody(file, (ls) =>
    ls.filter((l) => !isPending(l)).map((l) => l.replace("in summer", "in spring")),
  );
  const beside = await saved(file);
  expect(beside.text).toContain("put back in your files as the document has them");
  expect(beside.exit).toBe(0);
});
