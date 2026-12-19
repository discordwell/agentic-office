// A person's own comment is never read as a change ao set aside, whatever its words: only a comment whose key the
// file's set-aside part holds is one. In a file with no tracked change, a person's comment that asks for a change in
// straight quotes (`Replace "nine" with "ten"`, `Delete "nine"`), or in the very words ao writes for a set-aside,
// gets no note on its ↳ line and no advice in the receipt of a save that types what it asks; and turning its line
// into "pending" is refused, so it never deletes her comment for a tracked change under her name.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { comments, lineOf, marks, p, r, turn } from "./testing/pond.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const YSMAY = "Ysmay Penhale";
const ASKED = "2025-11-20T09:00:00Z";

/** A file with no tracked change, and Ysmay's comment `text` on "nine" in the kiln's line. */
function kiln(text: string): string {
  const range = ['<w:commentRangeStart w:id="0"/>', r("nine"), '<w:commentRangeEnd w:id="0"/>'];
  const ref = '<w:r><w:commentReference w:id="0"/></w:r>';
  const file = wordFile(
    "Kiln.docx",
    [
      p(r("The kiln is fired at "), ...range, ref, r(" each morning.")),
      p(r("The glaze shelf holds forty pots.")),
    ].join(""),
  );
  withComments(
    file,
    `<w:comment w:id="0" w:author="${YSMAY}" w:date="${ASKED}" w:initials="YP"><w:p w14:paraId="1C2D3E4F" w14:textId="77777777"><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:comment>`,
  );
  return file;
}

const ASKS: readonly (readonly [string, string, string])[] = [
  ["a replacement", 'Replace "nine" with "ten"', "ten"],
  ["a deletion", 'Delete "nine"', ""],
  ["ao's own words for a set-aside", 'Ferrol Quaye suggested: replace "nine" with "ten"', "ten"],
];

const typed = (file: string, to: string): void =>
  editBody(file, (ls) => ls.map((l) => (/^\s*↳/u.test(l) ? l : l.replace("at nine each", to === "" ? "at each" : `at ${to} each`))));

describe("a person's comment that asks for a change, in a file with no tracked change", () => {
  for (const flags of [[], ["--track"]])
    for (const [what, text, to] of ASKS)
      it(`is no set-aside: no note, no advice, and its line turned into "pending" is refused (${what}${flags.length > 0 ? ", tracked" : ""})`, async () => {
        const file = kiln(text);
        expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
        const line = `  ↳ comment #1 by ${YSMAY} on "nine": ${text}`;
        expect(bodyLines(file).filter((l) => /^\s*↳/u.test(l))).toEqual([line]);
        typed(file, to);
        const s = await runAo(["save", file, ...flags], {});
        expect(s.exit, s.text).toBe(0);
        expect(s.text).not.toContain("suggested");
        expect(s.text).not.toContain('"pending"');
        expect(comments(file)).toEqual([`${YSMAY} ${ASKED}: ${text}`]);

        turn(file, (l) => l.startsWith(`  ↳ comment #1 by ${YSMAY}`), "comment", "pending");
        const before = mainXml(file);
        const taken = await runAo(["save", file, ...flags], {});
        expect(taken.exit, taken.text).not.toBe(0);
        expect(taken.text).toContain("does not say a change ao set aside");
        expect(mainXml(file)).toBe(before);
        expect(comments(file)).toEqual([`${YSMAY} ${ASKED}: ${text}`]);
        expect(marks(mainXml(file)).filter((m) => m.includes(YSMAY))).toEqual([]);
        expect(lineOf(file, "The kiln")).toContain(to === "" ? "fired at each morning" : `fired at ${to} each`);
      });
});
