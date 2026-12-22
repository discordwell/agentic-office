// A new comment that quotes words a reject in the same save takes out of its line would sit on no words: it is refused,
// naming the words and those the reject puts back, and nothing is written, in a paragraph and in a table cell alike.
// Written on the words put back, the comment and the reject are saved together.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { comments, del, ins, marks, p, r } from "./testing/pond.ts";
import { para, table } from "./testing/nested.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const IBBET = 'w:author="Ibbet Carveth" w:date="2026-06-11T13:30:00Z"';

/** Ibbet's replacement's two ↳ lines turned to "reject", and a comment on `words` under them. */
const rejectWith = (file: string, words: string): void =>
  editBody(file, (ls) =>
    ls.flatMap((l) => {
      if (!/↳ pending (deletion|insertion) by Ibbet Carveth,/u.test(l)) return [l];
      const turned = l.replace("↳ pending ", "↳ reject ");
      return l.includes("insertion") ? [turned, `  ↳ comment on "${words}": Too many?`] : [turned];
    }),
  );

it("a comment on words the same save's reject takes out is refused by name; on the words it puts back, saved", async () => {
  const file = wordFile(
    "boats.docx",
    [p(r("The boat seats "), del(11, IBBET, "six"), ins(12, IBBET, "eight"), r(" rowers.")), p(r("The oars hang in the shed."))].join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  rejectWith(file, "eight");
  const at = bodyLines(file).findIndex((l) => l.includes('↳ comment on "eight"')) + 1;
  const refused = await runAo(["save", file], {});
  expect(refused.exit).toBe(1);
  expect(refused.text).toContain(
    `body.md line ${at}: A comment quotes words of the line just above it, and the reject of this save takes "eight" out of that line, which would leave the comment on no words: comment on words the line holds after the reject, as "six", which it puts back.`,
  );
  expect(comments(file)).toEqual([]);
  expect(marks(mainXml(file))).toHaveLength(2);
  editBody(file, (ls) => ls.map((l) => l.replace('↳ comment on "eight"', '↳ comment on "six"')));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(marks(mainXml(file))).toEqual([]);
  expect(bodyLines(file)).toContain('  ↳ comment #1 by Author on "six": Too many?');
});

it("in a table cell, a comment on words the reject takes out is refused by name; on the words it puts back, saved", async () => {
  const seats = p(r("seats "), del(21, IBBET, "six"), ins(22, IBBET, "eight"));
  const file = wordFile(
    "crews.docx",
    [para("The crews row each week."), table([[para("boat"), para("crew")], [para("gig"), seats]], 3000), para("The oars hang in the shed.")].join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  rejectWith(file, "eight");
  const at = bodyLines(file).findIndex((l) => l.includes('↳ comment on "eight"')) + 1;
  const refused = await runAo(["save", file], {});
  expect(refused.exit, refused.text).toBe(1);
  expect(refused.text).toContain(
    `body.md line ${at}: A comment quotes words of the line just above it, and the reject of this save takes "eight" out of that line, which would leave the comment on no words: comment on words the line holds after the reject, as "six", which it puts back.`,
  );
  expect(comments(file)).toEqual([]);
  expect(marks(mainXml(file))).toHaveLength(2);
  editBody(file, (ls) => ls.map((l) => l.replace('↳ comment on "eight"', '↳ comment on "six"')));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(marks(mainXml(file))).toEqual([]);
  expect(bodyLines(file)).toContain('  ↳ comment #1 by Author on "six": Too many?');
});
