// A later ao bring is quiet about what the file already holds: a copy that lacks pending changes and comments the
// file has gets one line saying how many it does not hold and that they stay, not one line for each.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { caspian, ELOWEN, elowen, ins, p, pondRules, r, wenna } from "./testing/pond.ts";

afterEach(removeCopies);

it("gives one line for the file's pending changes and comments a later copy does not hold", async () => {
  const file = pondRules("Pond rules.docx");
  // Wenna's and Caspian's copies, then Elowen's: one replacement clashes with another, so the file holds a comment.
  expect((await runAo(["bring", file, wenna(), caspian(), elowen()], {})).exit).toBe(0);
  const lines = bodyLines(file);
  const pending = lines.filter((l) => /^\s*↳ pending /u.test(l)).length;
  const threads = lines.filter((l) => /^\s*↳ comment #/u.test(l)).length;
  const one = pondRules("Pond rules (Elowen, later).docx", {
    shed: p(
      r("Volunteers meet at the "),
      ins(32, ELOWEN, "green "),
      r("shed on the last Saturday."),
    ),
  });
  const said = await runAo(["bring", file, one], {});
  expect(said.exit, said.text).toBe(0);
  const listed = said.text.split("\n").filter((l) => l.startsWith("- "));
  expect(listed).toEqual([
    "- Pond rules (Elowen, later).docx: Elowen Carnsew 1 change, 0 comments",
    `- Pond rules (Elowen, later).docx does not hold ${pending} of the file's pending changes or ${threads} of its comments as the file does: they stay as the file has them.`,
  ]);
});
