// A tracked save that leaves an existing comment's range on deleted words only names it in the receipt on a line of its
// own: Word does not show it until the change is decided, and a reply takes in the kept words beside them. None for a
// comment whose range still takes in a kept word.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const RULE =
  "The tenant may keep one small dog in the flat, provided that it is kept on a lead in the shared hallways and garden at all times and is never left alone";
const NEW_RULE =
  "No animals of any kind may be brought into the building without the written consent of the landlord";

/** The receipt of a tracked save of the rule with a comment on `on`, the line's `from` replaced by `to`. */
async function saved(on: string, from: string, to: string): Promise<string> {
  const [head, tail] = [RULE.slice(0, RULE.indexOf(on)), RULE.slice(RULE.indexOf(on) + on.length)];
  const file = wordFile(
    "Rules.docx",
    `<w:p>${t(head)}<w:commentRangeStart w:id="7"/>${t(on)}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>${t(`${tail}.`)}</w:p>`,
  );
  withComments(
    file,
    `<w:comment w:id="7" ${HERS} w:initials="IT"><w:p>${t("Cats too?")}</w:p></w:comment>`,
  );
  await runAo(["open", file, "--track"], {});
  editBody(file, (lines) => lines.map((l) => (/^\s*↳ /u.test(l) ? l : l.replace(from, to))));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

const named = (text: string): number =>
  text
    .split("\n")
    .filter((l) => /^- note: body\.md line \d+: comment #1 by /u.test(l))
    .filter((l) => l.includes("until the change is decided") && l.includes("reply #1")).length;

describe("an existing comment a tracked save leaves on deleted words only", () => {
  it("is named once where a rewrite strikes every word of its range", async () => {
    expect(named(await saved("The tenant may keep one small dog", RULE, NEW_RULE))).toBe(1);
  });

  it("is named once where a deletion strikes every word of its range", async () => {
    expect(named(await saved("one small dog", "one small dog ", ""))).toBe(1);
  });

  it("is not named where its range still takes in a kept word", async () => {
    expect(named(await saved("one small dog", "small ", ""))).toBe(0);
  });
});
