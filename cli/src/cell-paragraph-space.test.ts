// Paragraphs of prose a session writes into one cell read dense when nothing spaces them apart: ao look names such a
// table once, with the ⟦table⟧ line's word that spaces every cell's paragraphs. A cell's paragraphs the session did
// not write keep the document's look and are never named. A stand-in soffice draws the page.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LEAD = "The society's aims for the spring.";
const FIRST = "Members will sew six new box kites for the spring flying days on the common.";
const SECOND =
  "Each kite will be lent to a school for one whole term, with its line and a spare spar.";
/** A cell paragraph with no space before or after it. */
const tight = (text: string): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (...paras: readonly string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
const table = (answer: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(tight("Spring task"))}${cell(tight("Kite plan"))}</w:tr><w:tr>${cell(tight("What will the society do?"))}${cell(...answer.map(tight))}</w:tr></w:tbl>`;
const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

async function saved(file: string, edit: (line: string) => string): Promise<void> {
  editBody(file, (lines) => lines.map(edit));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
}

/** The look's notes on tables. */
async function notes(file: string): Promise<string[]> {
  const look = await runAo(["look", file], drawing([[LEAD, "Spring task Kite plan"]]));
  expect(look.exit, look.text).toBe(0);
  return look.text.split("\n").filter((l) => l.startsWith("table "));
}

const anchor = (l: string | undefined): string => /^\{([0-9a-z]{6})\}/u.exec(l ?? "")?.[1] ?? "?";

describe("paragraphs a session wrote into one cell with no space between them", () => {
  it("name their table once, with the word that spaces its cells' paragraphs, and not once it is written", async () => {
    const file = wordFile("Society plans.docx", `${para(LEAD)}${table(["Type here."])}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    await saved(file, (l) => l.replace("| Type here. |", `| ${FIRST} ¶ ${SECOND} |`));
    const lines = bodyLines(file);
    const said = await notes(file);
    expect(said).toEqual([
      `table {${anchor(lines.find((l) => l.includes("⟦table")))}}: cells this session wrote hold paragraphs with no space between them, as in its row {${anchor(lines.find((l) => l.includes("What will the society do?")))}}: [cells 6 pt after] in its ⟦table⟧ line's [ ] spaces every cell's paragraphs.`,
    ]);
    await saved(file, (l) =>
      l.includes("⟦table")
        ? l.replace(
            /^(\{[0-9a-z]{6}\} )(?:\[([^\]]*)\] )?/u,
            (_, head: string, words?: string) =>
              `${head}[${words === undefined ? "" : `${words} · `}cells 6 pt after] `,
          )
        : l,
    );
    expect(await notes(file)).toEqual([]);
  });
});

describe("a cell's paragraphs the session did not write", () => {
  it("are not named, though nothing spaces them apart", async () => {
    const file = wordFile("Society plans.docx", `${para(LEAD)}${table([FIRST, SECOND])}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    await saved(file, (l) => l.replace("aims for the spring", "aims for the summer"));
    expect(await notes(file)).toEqual([]);
  });
});
