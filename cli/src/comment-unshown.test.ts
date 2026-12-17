// A comment whose range holds deleted words only is one Word does not show, as another tool or a person in Word may
// leave it: commented, then deleted, or deleted, then commented. Its line in the folder says so, and ao look names it
// on the page that holds its line. A comment on a kept word and the deleted words after it, which Word shows, is marked
// with that word; a comment on kept words is not marked.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies, reopenedLines } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string): string => `<w:p>${r(t)}</w:p>`;
const HERS = 'w:author="Oriel Venn" w:date="2026-11-30T09:00:00Z"';
const start = (id: number): string => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id: number): string => `<w:commentRangeEnd w:id="${id}"/>`;
const ref = (id: number): string => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
/** A deletion of `t`, and inside it after the words, when given, a comment's range end and reference. */
const del = (id: number, t: string, closes?: number): string =>
  `<w:del w:id="${id}" ${HERS}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r>${closes === undefined ? "" : `${end(closes)}${ref(closes)}`}</w:del>`;
const comment = (id: number, t: string): string =>
  `<w:comment w:id="${id}" ${HERS} w:initials="OV"><w:p>${r(t)}</w:p></w:comment>`;

const NOTICE = [
  p("Moorings notice"),
  // Deleted, then commented: the range around the deletion, the reference after it.
  `<w:p>${r("Boats moor ")}${start(1)}${del(11, "on the north wall ")}${end(1)}${ref(1)}${r("for a week.")}</w:p>`,
  // Commented, then deleted: the range starts before the deletion and ends inside it, with the reference.
  `<w:p>${r("Fees are paid ")}${start(2)}${del(12, "at the office ", 2)}${r("by Friday.")}</w:p>`,
  // A kept word and the deleted words after it, the range's end and reference inside the deletion.
  `<w:p>${r("Keys are ")}${start(3)}${r("held")}${del(13, " by the warden", 3)}${r(".")}</w:p>`,
  `<w:p>${start(4)}${r("Gates shut at ten.")}${end(4)}${ref(4)}</w:p>`,
].join("");

function notice(): string {
  const file = wordFile("Moorings notice.docx", NOTICE);
  withComments(
    file,
    [
      comment(1, "Which wall now?"),
      comment(2, "Which desk?"),
      comment(3, "Held by whom?"),
      comment(4, "Summer only."),
    ].join(""),
  );
  return file;
}

const comments = (lines: readonly string[]): string[] =>
  lines.filter((l) => /^\s*↳ comment #/u.test(l)).map((l) => l.trim());
const NOT_SHOWN = "(on deleted words only, which Word does not show)";
const WANTED = [
  `↳ comment #1 by Oriel Venn on "on the north wall" ${NOT_SHOWN}: Which wall now?`,
  `↳ comment #2 by Oriel Venn on "at the office" ${NOT_SHOWN}: Which desk?`,
  '↳ comment #3 by Oriel Venn on "by the warden" (its range takes in "held" so that Word shows it): Held by whom?',
  '↳ comment #4 by Oriel Venn on "Gates shut at ten.": Summer only.',
];

describe("comments on deleted words in a file from another tool", () => {
  it("are listed as Word shows them, and a fresh open of a copy lists them the same", async () => {
    const file = notice();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect({
      open: comments(bodyLines(file)),
      reopened: comments(await reopenedLines(file)),
    }).toEqual({ open: WANTED, reopened: WANTED });
  });

  it("are named by ao look on the page that holds their lines", async () => {
    const file = notice();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const look = await runAo(
      ["look", file],
      drawing([
        ["Moorings notice", "Boats moor for a week.", "Fees are paid by Friday."],
        ["Keys are held.", "Gates shut at ten."],
      ]),
    );
    expect(look.exit, look.text).toBe(0);
    const pages = look.text.split("\n").filter((l) => /^page \d/u.test(l));
    expect({
      first: pages[0]?.includes(
        " · comments #1, #2 on deleted words only, which Word does not show: ",
      ),
      second: pages[1]?.includes("Word does not show"),
    }).toEqual({ first: true, second: false });
  });
});
