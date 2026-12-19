// Turning a set-aside comment back into its change deletes only the other comments ao set aside on the same words,
// those whose key the file's set-aside part holds. A comment a person wrote stays, though its words read as ao's older
// form does (`Replace "a" with "b"`): it is in the file after the take, on the words that stand there, and the receipt
// does not say it went. So does a comment of that form ao wrote before it kept keys. Turning both in one save is
// refused, as for two sides ao set aside.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { comments, del, ins, marks, p, r, turn } from "./testing/pond.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const YSOLDE = 'w:author="Ysolde Vellacott" w:date="2026-10-14T09:20:00Z"';
const HERS = [
  'del Ysolde Vellacott 2026-10-14T09:20:00Z "300"',
  'ins Ysolde Vellacott 2026-10-14T09:20:00Z "350"',
];

/** Ysolde's pending replacement of "300" with "350", under a comment `text` of the author and date `who`. */
function stalls(name: string, who: string, text: string): string {
  const file = wordFile(
    name,
    [
      p(
        r("The rent is "),
        '<w:commentRangeStart w:id="0"/>',
        del(11, YSOLDE, "300"),
        ins(12, YSOLDE, "350"),
        '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>',
        r(" for each stall."),
      ),
      p(r("The market opens at eight on fair days.")),
    ].join(""),
  );
  withComments(
    file,
    `<w:comment w:id="0" ${who} w:initials="X"><w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:comment>`,
  );
  return file;
}

/** Ysolde's replacement set aside in a comment by a save of its own. */
async function setAside(file: string): Promise<void> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  turn(file, (l) => l.includes("pending deletion by Ysolde Vellacott,"), "pending", "comment");
  const aside = await runAo(["save", file], {});
  expect(aside.exit, aside.text).toBe(0);
  expect(marks(mainXml(file))).toEqual([]);
}

const ysoldes = (l: string): boolean => l.includes(": Ysolde Vellacott suggested: ");

describe("a set-aside comment turned back into its change", () => {
  it("keeps a person's comment on the same words that reads like a change, on the words that stand there", async () => {
    const file = stalls(
      "Stalls.docx",
      'w:author="Morwen Dace" w:date="2026-11-02T16:45:00Z"',
      'Replace "300" with "320"',
    );
    await setAside(file);
    turn(file, ysoldes, "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(comments(file)).toEqual(['Morwen Dace 2026-11-02T16:45:00Z: Replace "300" with "320"']);
    expect(back.text).not.toContain("Deleted");
    expect(marks(mainXml(file))).toEqual(HERS);
    expect(bodyLines(file).filter((l) => l.includes("↳ comment"))).toEqual([
      '  ↳ comment #1 by Morwen Dace on "350" (turn "comment" into "pending" to make it Morwen Dace\'s change): Replace "300" with "320"',
    ]);
  });

  it("keeps a comment of the older form with no key, and refuses to take it in the same save", async () => {
    const JOWAN = 'w:author="Jowan Keast" w:date="2026-10-20T11:00:00Z"';
    const file = stalls("Stalls.docx", JOWAN, 'Replace "300" with "325"');
    await setAside(file);
    turn(file, (l) => /↳ comment #\d+ by /u.test(l), "comment", "pending");
    const both = await runAo(["save", file], {});
    expect(both.exit).not.toBe(0);
    expect(both.text).toMatch(
      /Not saved: body\.md line \d+: the comment ".+" says a change of the same words as .+'s, which this save takes: turn only one of them into "pending"/u,
    );
    turn(file, (l) => l.includes("↳ pending #") && !ysoldes(l), "pending", "comment");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(comments(file)).toEqual(['Jowan Keast 2026-10-20T11:00:00Z: Replace "300" with "325"']);
    expect(back.text).not.toContain("Deleted");
    expect(marks(mainXml(file))).toEqual(HERS);
  });
});
