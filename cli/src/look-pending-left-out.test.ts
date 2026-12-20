// ao look draws a Word file as it reads with its pending changes accepted, so its pages lack the struck and
// underlined words a reader of the file in Word still sees: the look's text says how many it leaves out and whose. A
// stand-in soffice draws the page.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const by = (who: string): string => `w:author="${who}" w:date="2026-10-02T09:00:00Z"`;

it("says how many pending changes its drawing leaves out, and whose", async () => {
  const file = wordFile(
    "Shed list.docx",
    [
      `<w:p>${r("The shed holds ")}<w:del w:id="3" ${by("Odo Pelt")}><w:r><w:delText>two </w:delText></w:r></w:del>${r("ladders.")}</w:p>`,
      `<w:p>${r("The rakes hang")}<w:ins w:id="4" ${by("Wenna Coyle")}>${r(" by the door")}</w:ins>${r(".")}</w:p>`,
      `<w:p>${r("The sieve is")}<w:ins w:id="5" ${by("Odo Pelt")}>${r(" new")}</w:ins>${r(".")}</w:p>`,
    ].join(""),
  );
  const look = await runAo(
    ["look", file],
    drawing([["The shed holds ladders. The rakes hang by the door. The sieve is new."]]),
  );
  expect(look.exit, look.text).toBe(0);
  expect(look.text.split("\n")[1]).toBe(
    "Not drawn: the file's 3 pending changes, which a reader of it in Word still sees marked (2 by Odo Pelt, 1 by Wenna Coyle).",
  );
});
