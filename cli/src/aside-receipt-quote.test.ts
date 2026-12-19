// The receipt of a save that sets a pending change aside in a comment, or makes such a comment its change again,
// quotes the paragraph as it reads: words the agent's own tracked edit typed in it are there, and the words that edit
// struck are not.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { del, ins, p, r, turn } from "./testing/pond.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ELESTREN = 'w:author="Elestren Nankervis" w:date="2026-07-02T10:00:00Z"';

async function saved(file: string): Promise<string> {
  const s = await runAo(["save", file, "--track"], {});
  expect(s.exit, s.text).toBe(0);
  return s.text;
}

describe("a set-aside save's receipt, beside the agent's own tracked edit of the paragraph", () => {
  it("quotes the paragraph as it reads, setting aside and taking back", async () => {
    const file = wordFile(
      "rota.docx",
      p(r("The ferry runs "), del(11, ELESTREN, "twice"), ins(12, ELESTREN, "three times"), r(" a day in winter.")),
    );
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("a day in winter", "a day in spring")));
    await saved(file);
    turn(file, (l) => l.includes("pending deletion by Elestren Nankervis,"), "pending", "comment");
    expect(await saved(file)).toContain('- In "The ferry runs twice a day in spring.", Elestren Nankervis\'s pending replacement');
    turn(file, (l) => l.includes(": Elestren Nankervis suggested: "), "comment", "pending");
    expect(await saved(file)).toContain('- In "The ferry runs twice a day in spring.", the comment that says');
  });
});
