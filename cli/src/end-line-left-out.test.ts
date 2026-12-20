// The ⟦end of the document⟧ line is the last section's page set-up, no block: a save whose body leaves it out deletes
// nothing, puts it back, and says so, where the guide's rule that leaving a ⟦…⟧ line out deletes what it stands for
// does not hold.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NOTE =
  "the ⟦end of the document⟧ line stays, since it is the page set-up of the last section and no block: leaving it out deletes nothing, and its [ ] changes the page";

it("a body that leaves the end line out is saved with a note that it stays and why, and the line comes back", async () => {
  const file = wordFile("Shed rota.docx", "<w:p><w:r><w:t>The shed opens at nine.</w:t></w:r></w:p>");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const end = (l: string): boolean => l.endsWith("⟦end of the document⟧");
  editBody(file, (lines) => lines.filter((l) => !end(l)));
  const alone = await runAo(["save", file], {});
  expect(alone.exit, alone.text).toBe(0);
  expect(alone.text).toContain(NOTE);
  editBody(file, (lines) => lines.filter((l) => !end(l)).map((l) => l.replace("nine", "ten")));
  const edited = await runAo(["save", file], {});
  expect(edited.exit, edited.text).toBe(0);
  expect(edited.text).toContain(NOTE);
  expect(bodyLines(file).filter(end)).toHaveLength(1);
});
