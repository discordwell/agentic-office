// A Word save's receipt names the saved file's tracked changes and comments as the file holds them, so a count in the
// reply quotes the file, not the receipt's changed lines: in each paragraph, words one after another under changes of
// one kind, author and date are one change, as a reviewer reads them, format changes among them; another's pending
// changes count, and its comments with replies.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** A paragraph with another person's pending insertion at its end. */
const PENDING =
  '<w:p><w:r><w:t xml:space="preserve">Fuel is paid by </w:t></w:r><w:ins w:id="1" w:author="Tove Brask" w:date="2026-10-01T00:00:00Z"><w:r><w:t>card</w:t></w:r></w:ins></w:p>';

it("names the saved file's tracked changes, each kind, and its comments, by the words the file holds", async () => {
  const file = wordFile(
    "Van rota.docx",
    [para("The van leaves at nine sharp."), para("Drivers sign the log."), PENDING].join(""),
  );
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.flatMap((l) =>
      l.endsWith("The van leaves at nine sharp.")
        ? [l.replace("nine sharp", "ten")]
        : l.endsWith("Drivers sign the log.")
          ? [l, '↳ comment on "log": Keep the log in the glovebox.']
          : [l],
    ),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const [first = "", second = ""] = saved.text.split("\n");
  expect(first).toMatch(/^Saved Van rota\.docx: /u);
  // "nine sharp" deleted and "ten" inserted, and the pending "card": three changes; one comment.
  expect(/^The saved file holds ([^:]*):/u.exec(second)?.[1]).toBe(
    "3 tracked changes (2 insertions, 1 deletion) and 1 comment",
  );
});

it("counts the tracked format changes it wrote among the file's tracked changes", async () => {
  const file = wordFile(
    "Loom notes.docx",
    [para("The heddle frame was oiled."), para("The warp held 34 picks.")].join(""),
  );
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) => l.replace("heddle frame", "*heddle frame*").replace("34 picks", "forty picks")),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  // "heddle frame" made italic; "34" deleted and "forty" inserted.
  expect(/^The saved file holds ([^:]*):/mu.exec(saved.text)?.[1]).toBe(
    "3 tracked changes (1 insertion, 1 deletion, 1 format change)",
  );
});

it("counts comments and their replies apart, as the folder's guide counts them", async () => {
  const marked = (id: number, text: string): string =>
    `<w:p><w:commentRangeStart w:id="${id}"/><w:r><w:t xml:space="preserve">${text}</w:t></w:r><w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r></w:p>`;
  const comment = (id: number, text: string): string =>
    `<w:comment w:id="${id}" w:author="Wenna Coyle" w:date="2026-10-02T09:00:00Z" w:initials="WC"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
  const file = wordFile(
    "Loom notes.docx",
    [marked(1, "The heddle frame was oiled."), marked(2, "The warp held 34 picks.")].join(""),
  );
  withComments(file, comment(1, "Which oil?") + comment(2, "Count again."));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.flatMap((l) => (l.includes("Which oil?") ? [l, "  ↳ reply #1: Linseed."] : [l])),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(/^The saved file holds ([^:]*):/mu.exec(saved.text)?.[1]).toBe("2 comments and 1 reply");
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  expect(/^Holds: .*$/mu.exec(guide)?.[0]).toBe("Holds: 2 comments · 1 reply");
});
