// The ↳ line of a comment ao set aside a change in holds the comment's own words and nothing of ao's: a note there on
// how to turn it was read, and repeated, as part of the comment. The guide says how it is turned, once. A save that
// types the words of such a change says how to make it the reviewer's from the folder as it now is: the comment's
// number and line of after the save, and nothing where the same save deleted the comment.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const DAY = "2026-10-12";
const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const change =
  `<w:del w:id="11" w:author="Isolde Varnham" w:date="${DAY}T09:00:00Z"><w:r><w:delText>40</w:delText></w:r></w:del>` +
  `<w:ins w:id="12" w:author="Isolde Varnham" w:date="${DAY}T09:00:00Z"><w:r><w:t>45</w:t></w:r></w:ins>`;

/** A slipway fee with a comment of Tobin's on its first words, then Isolde's change of 40 to 45 set aside. */
async function asideAfterHis(): Promise<string> {
  const his = `<w:commentRangeStart w:id="0"/>${r("The slipway")}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`;
  const file = wordFile(
    "Slipway.docx",
    `<w:p>${his}${r(" costs ")}${change}${r(" a week.")}</w:p>`,
  );
  withComments(
    file,
    `<w:comment w:id="0" w:author="Tobin Oakhurst" w:date="${DAY}T10:00:00Z"><w:p>${r("Which slipway?")}</w:p></w:comment>`,
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace("↳ pending deletion by", "↳ comment deletion by")));
  const s = await runAo(["save", file], {});
  expect(s.exit, s.text).toBe(0);
  return file;
}

const SAYS = 'Isolde Varnham suggested: replace "40" with "45"';
const TURN = 'turn its "comment" into "pending" in a save with no other edit';
const under = (file: string): string[] => bodyLines(file).filter((l) => l.includes("↳"));
const guide = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
/** The fee typed as 45, and the ↳ lines that hold `gone` deleted. */
const typed = (file: string, gone: string | null): void =>
  editBody(file, (ls) =>
    ls
      .filter((l) => gone === null || !l.includes("↳") || !l.includes(gone))
      .map((l) => (l.includes("↳") ? l : l.replace("costs 40", "costs 45"))),
  );

describe("the ↳ line of a comment that holds a change set aside", () => {
  it("holds its number, author, quote and words alone, and the guide says how it is turned", async () => {
    const file = await asideAfterHis();
    expect(under(file)).toEqual([
      '  ↳ comment #1 by Tobin Oakhurst on "The slipway": Which slipway?',
      `  ↳ comment #2 by Agent on "40": ${SAYS}`,
    ]);
    expect(guide(file)).toContain(TURN);
  });

  it("is not spoken of in the guide of a file that holds none", async () => {
    const file = wordFile("Slipway.docx", `<w:p>${r("The slipway costs 40 a week.")}</w:p>`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(guide(file)).not.toContain(TURN);
  });
});

describe("the advice of a save that typed a set-aside change's words", () => {
  it("names the comment's number and line as the save left them", async () => {
    const file = await asideAfterHis();
    typed(file, "Which slipway?");
    const s = await runAo(["save", file], {});
    expect(under(file)).toHaveLength(1);
    const at = bodyLines(file).findIndex((l) => l.includes(SAYS)) + 1;
    expect(s.text).toContain(
      `"45", typed by this save, is what comment #1 (body.md line ${at}) says Isolde Varnham suggested`,
    );
  });

  it("is not given for a comment the same save deleted", async () => {
    const file = await asideAfterHis();
    typed(file, SAYS);
    const s = await runAo(["save", file], {});
    expect(s.text).toContain(`thread "${SAYS}" deleted`);
    expect(s.text).not.toContain('into "pending"');
    expect(s.text).not.toContain("typed by this save");
  });
});
