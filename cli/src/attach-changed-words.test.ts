// A ↳ line a save puts back because the agent changed more than its decision word names the words it changed, so a
// resolve held back by one changed letter of the quoted words says which.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it("a resolve whose quoted words lost a letter is put back naming the word it changed", async () => {
  const file = wordFile(
    "Trip plan.docx",
    `<w:p><w:r><w:t xml:space="preserve">We are </w:t></w:r><w:commentRangeStart w:id="1"/><w:r><w:t>travelling by bus</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> to the lake.</w:t></w:r></w:p>`,
  );
  withComments(
    file,
    `<w:comment w:id="1" w:author="Wenna Coyle" w:date="2026-10-02T09:00:00Z" w:initials="WC"><w:p><w:r><w:t>Is the bus booked?</w:t></w:r></w:p></w:comment>`,
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) =>
      l.includes("↳ comment #1") ? l.replace("comment #1", "resolved #1").replace("travelling", "traveling") : l,
    ),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain(
    'your line has "traveling" where the document has "travelling", and only its decision word may change.',
  );
});
