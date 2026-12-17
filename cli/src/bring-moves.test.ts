// ao bring of a move a copy marks: the words it takes from one paragraph and the words it puts in another come in as
// one move under the reviewer's name and date, its two ranges named alike; accepting it moves the words, rejecting it
// gives the file back.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TOBIN = 'w:author="Tobin Oakhurst" w:date="2026-12-02T10:30:00Z"';
const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const NOTICES = "Notices go on the board by the slipway door.";
const LOST = " Lost property goes to the office.";
const JUNIORS = "Juniors row only with a coach on the bank.";
const lines = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => l.trim() !== "" && !/^\s*↳ |^\[/u.test(l))
    .map((l) => l.replace(/^\{[^}]*\}\s*/u, ""));

it("brings a move as one move, its two halves under the reviewer, and its decisions move the words or keep them", async () => {
  const file = wordFile("Rules.docx", p(r(NOTICES + LOST)) + p(r(JUNIORS)));
  const copy = wordFile(
    "Rules (Tobin).docx",
    p(
      r(NOTICES),
      `<w:moveFromRangeStart w:id="1" ${TOBIN} w:name="move1"/><w:moveFrom w:id="2" ${TOBIN}>${r(LOST)}</w:moveFrom><w:moveFromRangeEnd w:id="1"/>`,
    ) +
      p(
        r(JUNIORS),
        `<w:moveToRangeStart w:id="3" ${TOBIN} w:name="move1"/><w:moveTo w:id="4" ${TOBIN}>${r(LOST)}</w:moveTo><w:moveToRangeEnd w:id="3"/>`,
      ),
  );
  const said = await runAo(["bring", file, copy], {});
  expect(said.exit, said.text).toBe(0);
  expect(said.text).not.toContain("Not brought as it stood");
  const xml = mainXml(file);
  expect(xml).toMatch(
    new RegExp(
      `<w:moveFrom w:id="\\d+" ${TOBIN}><w:r><w:t xml:space="preserve">${LOST}</w:t></w:r></w:moveFrom>`,
      "u",
    ),
  );
  expect(xml).toMatch(
    new RegExp(
      `<w:moveTo w:id="\\d+" ${TOBIN}><w:r><w:t xml:space="preserve">${LOST}</w:t></w:r></w:moveTo>`,
      "u",
    ),
  );
  const names = [...xml.matchAll(/<w:move(?:From|To)RangeStart [^>]*w:name="([^"]+)"/gu)].map(
    (m) => m[1],
  );
  expect(names).toHaveLength(2);
  expect(names[0]).toBe(names[1]);
  const before = lines(file);
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*)↳ pending /u, "$1↳ accept ")));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(lines(file)).toEqual([NOTICES, JUNIORS + LOST]);
  await runAo(["undo", file], {});
  expect(lines(file)).toEqual(before);
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*)↳ pending /u, "$1↳ reject ")));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(lines(file)).toEqual([NOTICES + LOST, JUNIORS]);
});
