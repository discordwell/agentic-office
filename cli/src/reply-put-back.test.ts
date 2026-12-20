// A save whose only edit is a ↳ line a save puts back writes nothing and says so: not that no change was needed, as
// if the edit were already in the file, and not that the line is left as written, since the folder is laid out with
// the document's line.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it("says nothing was written where a save puts back the only line changed, and lays the line out as the file has it", async () => {
  const file = wordFile(
    "Lichen fund.docx",
    '<w:p><w:r><w:t xml:space="preserve">The lichen fund pays </w:t></w:r><w:commentRangeStart w:id="1"/><w:r><w:t>forty</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> grants a year.</w:t></w:r></w:p>',
  );
  withComments(
    file,
    '<w:comment w:id="1" w:author="Odo Pelt" w:date="2026-10-02T09:00:00Z" w:initials="OP"><w:p><w:r><w:t>Is forty right?</w:t></w:r></w:p></w:comment>',
  );
  expect((await runAo(["open", file, "--author", "Wenna Coyle"], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.flatMap((l) => (l.includes("Is forty right?") ? [l, "  ↳ reply #1: Yes, see the table below."] : [l])),
  );
  const replied = await runAo(["save", file, "--author", "Wenna Coyle"], {});
  expect(replied.exit, replied.text).toBe(0);
  editBody(file, (lines) => lines.map((l) => l.replace("see the table below.", "see the note above.")));
  const again = await runAo(["save", file, "--author", "Wenna Coyle"], {});
  const first = again.text.split("\n")[0] ?? "";
  expect(first).not.toContain("no change was needed");
  expect(first).toContain("nothing was written");
  expect(again.text).not.toContain("left in your files as you wrote them");
  expect(again.text).toContain("Not written, and put back in your files as the document has them:");
  expect(again.text).not.toContain("below..");
  expect(readFileSync(join(`${file}.ao`, "body.md"), "utf8")).toContain("see the table below.");
});
