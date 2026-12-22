// A column deleted from a table or added to it, and in the same save several cells of a row changed: a paragraph typed
// under a cell's words, a word of them, a whole row written anew. The columns say the table is the file's own, which
// keeps its look and its comment; it was made again as a plain new one, or the save was refused. A table that is made
// again leaves no empty paragraph beside it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { flowOf } from "./testing/flow.ts";
import { SAVES } from "./testing/lists.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";
import { decided, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const FILL = '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>';
const cell = (paragraphs: string, props = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${props}</w:tcPr>${paragraphs}</w:tc>`;
const row = (props: string, ...cells: string[]): string =>
  `<w:tr>${cells.map((c) => cell(c.startsWith("<") ? c : par(run(c)), props)).join("")}</w:tr>`;
const LAMP =
  `<w:commentRangeStart w:id="7"/>${run("Small brass lamp")}<w:commentRangeEnd w:id="7"/>` +
  '<w:r><w:commentReference w:id="7"/></w:r>';
const table = (...rows: string[]): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblCaption w:val="Store list"/></w:tblPr>' +
  `<w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${rows.join("")}</w:tbl>`;
const STORE = table(
  row(FILL, "Item", "Size", "Cost"),
  row("", "Rope", "Long and thick", "4 marks"),
  row("", "Nail", "Short", "9 marks"),
  row("", "Lamp", par(LAMP), "12 marks"),
);

type Rows = (rows: string[]) => string[];
const cells = (l: string): string[] => l.split("|").slice(1, -1);
const line = (l: string, now: readonly string[]): string => `${l.split("|")[0]}|${now.join("|")}|`;
/** Each row line without its first cell. */
const firstOut: Rows = (rows) => rows.map((l) => line(l, cells(l).slice(1)));
/** Each row line with a last cell of these words. */
const lastIn =
  (...words: string[]): Rows =>
  (rows) =>
    rows.map((l, k) => line(l, [...cells(l), ` ${words[k] ?? ""} `]));
/** Words of the row that holds `of`, each changed for the next. */
const typed =
  (of: string, ...pairs: (readonly [string, string])[]): Rows =>
  (rows) =>
    rows.map((l) => (l.includes(of) ? pairs.reduce((x, [a, b]) => x.replace(a, b), l) : l));
const all =
  (...edits: Rows[]): Rows =>
  (rows) =>
    edits.reduce((x, f) => f(x), rows);

async function saved(blocks: string, edit: Rows, ...flags: string[]) {
  const file = wordFile("Store list.docx", blocks);
  const asked = par(run("Is it lit?"));
  withComments(file, `<w:comment w:id="7" ${HERS} w:initials="IT">${asked}</w:comment>`);
  await runAo(["open", file], {});
  const isRow = (l: string): boolean => /^\{\w+\} \|/u.test(l);
  editBody(file, (ls) => {
    const at = ls.findIndex(isRow);
    return [...ls.slice(0, at), ...edit(ls.filter(isRow)), ...ls.slice(at).filter((l) => !isRow(l))];
  });
  const was = mainXml(file);
  const out = await runAo(["save", file, ...flags], {});
  return { file, was, exit: out.exit, text: out.text };
}
const around = (blocks: string): string => par(run("Before.")) + blocks + par(run("Counted weekly."));

describe.each(SAVES)("cells changed beside a column's change, saved $how", ({ how, flags }) => {
  it.each<[string, Rows, string]>([
    [
      "a paragraph typed under two cells of a row, a column deleted",
      all(firstOut, typed("brass", ["lamp", "lamp ¶ Of the hall."], ["12 marks", "12 marks ¶ Paid in May."])),
      "[Size | Cost / Long and thick | 4 marks / Short | 9 marks / Small brass lamp¶Of the hall. | 12 marks¶Paid in May.]",
    ],
    [
      "paragraphs typed under most cells of a column, a column deleted",
      all(
        firstOut,
        typed("brass", ["lamp", "lamp ¶ Of the hall."]),
        typed("Short", ["Short", "Short ¶ Bent."], ["9 marks", "9 marks ¶ Owed."]),
      ),
      "[Size | Cost / Long and thick | 4 marks / Short¶Bent. | 9 marks¶Owed. / Small brass lamp¶Of the hall. | 12 marks]",
    ],
    [
      "a word changed in two cells of a row, a column added",
      all(lastIn("Shelf", "A", "B", "C"), typed("brass", ["brass", "tin"], ["12", "13"])),
      "[Item | Size | Cost | Shelf / Rope | Long and thick | 4 marks | A / Nail | Short | 9 marks | B / Lamp | Small tin lamp | 13 marks | C]",
    ],
    [
      "a row written anew, a column deleted",
      all(firstOut, typed("Long", ["Long and thick", "Wide"], ["4 marks", "Free"])),
      "[Size | Cost / Wide | Free / Short | 9 marks / Small brass lamp | 12 marks]",
    ],
  ])("%s", async (_, edit, shown) => {
    const { file, was, exit, text } = await saved(around(STORE), edit, ...flags);
    expect(exit, text).toBe(0);
    const now = decided(file, "accept");
    expect(flowOf(now)).toEqual(["Before.", shown, "Counted weekly."]);
    expect(now).toContain('<w:tblCaption w:val="Store list"/>');
    expect(now).toContain('<w:commentReference w:id="7"/>');
    expect(now).toContain(FILL);
    expect(text).not.toContain("saved as a new table");
    if (how === "tracked") expect(flowOf(decided(file, "reject"))).toEqual(flowOf(was));
  });
});

it("a table made again directly, a cell's second paragraph kept, leaves no empty paragraph beside it", async () => {
  const two = par(run("Small brass lamp")) + par(run("Of the hall."));
  const store = table(row("", "Item", "Size", "Cost"), row("", "Lamp", two, "12 marks"));
  const { file, exit, text } = await saved(
    around(store),
    all(
      firstOut,
      typed("Size", ["Size", "Kind"], ["Cost", "Price"]),
      typed("hall", ["Small brass lamp", "Oil"], ["12 marks", "Free"]),
    ),
  );
  expect(exit, text).toBe(0);
  expect(text).toContain("saved as a new table");
  expect(flowOf(mainXml(file))).toEqual([
    "Before.",
    "[Kind | Price / Oil¶Of the hall. | Free]",
    "Counted weekly.",
  ]);
});
