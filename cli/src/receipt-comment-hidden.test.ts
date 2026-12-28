// A tracked save that strikes every word of an existing comment's range leaves the range on those words, with the new
// ones among them where the line is rewritten. Where nothing takes their place, the receipt names the comment on a line
// of its own: Word does not show it until the change is decided.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const RULE =
  "The tenant may keep one small dog in the flat, provided that it is kept on a lead in the shared hallways and garden at all times and is never left alone";
const NEW_RULE =
  "No animals of any kind may be brought into the building without the written consent of the landlord";

/** The receipt of a tracked save of the rule with a comment on `on`, the line's `from` replaced by `to`, and the folder's comment line. */
async function saved(on: string, from: string, to: string, end = "."): Promise<{ text: string; comment: string }> {
  const [head, tail] = [RULE.slice(0, RULE.indexOf(on)), RULE.slice(RULE.indexOf(on) + on.length)];
  const file = wordFile(
    "Rules.docx",
    `<w:p>${t(head)}<w:commentRangeStart w:id="7"/>${t(on)}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>${t(`${tail}${end}`)}</w:p>`,
  );
  withComments(
    file,
    `<w:comment w:id="7" ${HERS} w:initials="IT"><w:p>${t("Cats too?")}</w:p></w:comment>`,
  );
  await runAo(["open", file, "--track"], {});
  editBody(file, (lines) => lines.map((l) => (/^\s*↳ /u.test(l) ? l : l.replace(from, to))));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return { text: out.text, comment: bodyLines(file).find((l) => l.includes("↳ comment #1")) ?? "" };
}

const named = (saved: { text: string }): number =>
  saved.text
    .split("\n")
    .filter((l) => /^- note: body\.md line \d+: comment #1 by /u.test(l))
    .filter((l) => l.includes("until the change is decided")).length;

describe("an existing comment whose words a tracked save strikes", () => {
  it.each([
    ["the new words where a rewrite strikes every word of its range", "The tenant may keep one small dog", RULE, NEW_RULE, `on "${NEW_RULE}"`, 0],
    ["the struck ones where a deletion does, and the receipt names it", "one small dog", "one small dog ", "", 'on "one small dog" (on deleted words only', 1],
  ])("stands on %s", async (_, on, from, to, said, times) => {
    const out = await saved(on, from, to);
    expect(out.comment).toContain(said);
    expect(named(out)).toBe(times);
  });

  it("is named once where no word is left in the document", async () => {
    expect(named(await saved(RULE, RULE, "", ""))).toBe(1);
  });

  it("is not named where its range still takes in a kept word", async () => {
    expect(named(await saved("one small dog", "small ", ""))).toBe(0);
  });
});
