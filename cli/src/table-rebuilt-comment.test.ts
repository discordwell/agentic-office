// A table whose rows no longer fit its columns is saved as a new one, and a comment in a cell of the old one no longer
// stops the save. Written directly, the comment goes with the old table's words, as Word deletes a comment with them,
// and the receipt names it; tracked, it stays on the old table's struck words, which Reject gives back, its range
// reaching the next kept word, so that Word shows it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (body: string): string => `<w:p>${body}</w:p>`;
const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const note = (id: number, t: string): string =>
  `<w:comment w:id="${id}" ${HERS} w:initials="IT"><w:p>${r(t)}</w:p></w:comment>`;
const on = (id: number, t: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${r(t)}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const cell = (body: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(body)}</w:tc>`;
const row = (...cs: string[]): string => `<w:tr>${cs.map(cell).join("")}</w:tr>`;
const TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `${row(r("Goods"), r("Cost"))}${row(on(7, "Rope"), r("4.20"))}${row(r("Chain"), r("9.80"))}</w:tbl>`;
const BODY = p(r("Rope store")) + TABLE + p(`${r("Prices are ")}${on(8, "per metre")}${r(".")}`);

/** The table's rows rewritten as three cells each, its commented word kept in its cell; the save's text and file. */
async function rebuilt(track: boolean): Promise<{ exit: number; text: string; file: string }> {
  const file = wordFile("Rope store.docx", BODY);
  withComments(file, note(7, "Which length?") + note(8, "Or per coil?"));
  expect((await runAo(["open", file, ...(track ? ["--track"] : [])], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) =>
      l
        .replace("| Goods | Cost |", "| Item | Price | Stock |")
        .replace("| Rope | 4.20 |", "| Rope | 3.10 | 12 |")
        .replace("| Chain | 9.80 |", "| Cable | 8.40 | 5 |"),
    ),
  );
  const out = await runAo(["save", file], {});
  return { exit: out.exit, text: out.text, file };
}

const comments = (file: string): number =>
  (mainXml(file, "/word/comments.xml").match(/<w:comment /gu) ?? []).length;

describe("a table saved as a new one with a comment in a cell", () => {
  it("is written directly, the receipt naming the comment that went with the old table", async () => {
    const out = await rebuilt(false);
    expect({
      exit: out.exit,
      comments: comments(out.file),
      named:
        /^- note: [^\n]*: the comment "Which length\?" went with the words it sat on: deleting words removes their comments, as Word does\./mu.test(
          out.text,
        ),
    }).toEqual({ exit: 0, comments: 1, named: true });
  });

  it("is written tracked, the comment kept on the old table's struck words", async () => {
    const out = await rebuilt(true);
    expect({
      exit: out.exit,
      comments: comments(out.file),
      listed: bodyLines(out.file).some((l) =>
        /^\s*↳ comment #\d+ by Ines Tolvard on "Rope .*its range takes in "Prices" so that Word shows it/u.test(l),
      ),
    }).toEqual({ exit: 0, comments: 2, listed: true });
  });
});
