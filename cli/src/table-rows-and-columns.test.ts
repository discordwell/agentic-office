// A save that changes a table's columns and its rows at once changes them in the file's own table: its properties, its
// cells' looks, its merged cells and its comments stay, where the table was made again as a plain new one. Tracked,
// Reject gives the file's table back.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { withComments, wordFile } from "./testing/word.ts";
import { decided, par, run, wordsOf } from "./testing/word-links.ts";

afterEach(removeCopies);

const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const FILL = '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>';
const cell = (paragraphs: string, props = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${props}</w:tcPr>${paragraphs}</w:tc>`;
const words = (t: string, props = ""): string => cell(par(run(t)), props);
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const table = (...rows: string[]): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblCaption w:val="Store list"/></w:tblPr>' +
  `<w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${rows.join("")}</w:tbl>`;
const NAIL =
  `<w:commentRangeStart w:id="7"/>${run("Nail")}<w:commentRangeEnd w:id="7"/>` +
  '<w:r><w:commentReference w:id="7"/></w:r>';
const HEAD = row(words("Item", FILL), words("Size", FILL), words("Cost", FILL));
const ROPE = row(words("Rope"), words("Long"), words("4"));
const NAILS = row(cell(par(NAIL)), words("Short"), words("9"));
const PLAIN = table(HEAD, ROPE, NAILS);
const MERGED = '<w:gridSpan w:val="2"/>';
const SPANNED = table(row(words("Item and size", MERGED), words("Cost")), ROPE, NAILS);

const rowsIn = (xml: string): string[] =>
  (xml.match(/<w:tr[ >].*?<\/w:tr>/gsu) ?? []).map((r) =>
    (r.match(/<w:tc>.*?<\/w:tc>/gsu) ?? []).map(wordsOf).join(" | "),
  );
const isRow = (l: string): boolean => /^(?:\{\w+\})? *\|/u.test(l);

type Cells = (row: string[], k: number) => string[];
/** The table's row lines, each a list of its cells' words after its anchor, changed column by column. */
const columns =
  (change: Cells) =>
  (lines: string[]): string[] =>
    lines.map((l, k) => {
      const [anchor = "", ...cells] = l.split("|");
      return [anchor, ...change(cells.slice(0, -1), k), ""].join("|");
    });
const without = (at: number): Cells => (cells) => cells.filter((_, k) => k !== at);
const added = (at: number, ...texts: string[]): Cells => (cells, k) =>
  cells.toSpliced(at, 0, ` ${texts[k] ?? ""} `);

async function saved(
  body: string,
  flags: readonly string[],
  edit: (rows: string[]) => string[],
): Promise<{ readonly exit: number; readonly text: string; readonly file: string }> {
  const file = wordFile(
    "Store list.docx",
    par(run("Store list")) + body + par(run("Counted weekly.")),
  );
  const note = par(run("Which nail?"));
  withComments(file, `<w:comment w:id="7" ${HERS} w:initials="IT">${note}</w:comment>`);
  await runAo(["open", file], {});
  editBody(file, (ls) => {
    const at = ls.findIndex(isRow);
    const rows = ls.filter(isRow);
    return [...ls.slice(0, at), ...edit(rows), ...ls.slice(at).filter((l) => !isRow(l))];
  });
  const out = await runAo(["save", file, ...flags], {});
  return { exit: out.exit, text: out.text, file };
}

describe.each(SAVES)("rows and columns changed in one save, saved $how", ({ how, flags }) => {
  const kept = (xml: string): object => ({
    tables: xml.split("<w:tbl>").length - 1,
    caption: xml.includes('<w:tblCaption w:val="Store list"/>'),
    comment: xml.includes('<w:commentReference w:id="7"/>'),
    rows: rowsIn(xml),
  });
  const shaded = (xml: string): number => xml.split(FILL).length - 1;
  const OWN = { tables: 1, caption: true, comment: true };
  const FILE = { ...OWN, rows: ["Item | Size | Cost", "Rope | Long | 4", "Nail | Short | 9"] };

  /** What changes, the edit, how many cells the shaded first row has then, and the rows. */
  it.each<[string, (rows: string[]) => string[], number, string[]]>([
    [
      "a column deleted and a row added",
      (rows) => columns(without(1))(rows).toSpliced(2, 0, "| Tape | 7 |"),
      2,
      ["Item | Cost", "Rope | 4", "Tape | 7", "Nail | 9"],
    ],
    [
      "a column added and a row added",
      (rows) => [...columns(added(3, "Shelf", "A", "B"))(rows), "| Tape | Wide | 7 | C |"],
      4,
      [
        "Item | Size | Cost | Shelf",
        "Rope | Long | 4 | A",
        "Nail | Short | 9 | B",
        "Tape | Wide | 7 | C",
      ],
    ],
    [
      "a column deleted and a row deleted",
      (rows) => columns(without(1))(rows).toSpliced(1, 1),
      2,
      ["Item | Cost", "Nail | 9"],
    ],
    [
      "a column added and the first row deleted",
      (rows) => columns(added(0, "Shelf", "A", "B"))(rows).slice(1),
      0,
      ["A | Rope | Long | 4", "B | Nail | Short | 9"],
    ],
    [
      "a column deleted, a row deleted, one added and a word changed",
      (rows) => [
        ...columns(without(1))(rows).toSpliced(1, 1).map((l) => l.replace("Cost", "Price")),
        "| Tape | 7 |",
      ],
      2,
      ["Item | Price", "Nail | 9", "Tape | 7"],
    ],
    [
      "two columns added and a row added",
      (rows) => [
        ...columns(added(1, "Kind", "Hemp", "Steel"))(columns(added(3, "Shelf", "A", "B"))(rows)),
        "| Tape | Cloth | Wide | 7 | C |",
      ],
      5,
      [
        "Item | Kind | Size | Cost | Shelf",
        "Rope | Hemp | Long | 4 | A",
        "Nail | Steel | Short | 9 | B",
        "Tape | Cloth | Wide | 7 | C",
      ],
    ],
    [
      "a column added and a row moved",
      (rows) => {
        const [head = "", rope = "", nail = ""] = columns(added(3, "Shelf", "A", "B"))(rows);
        return [head, nail, rope];
      },
      4,
      ["Item | Size | Cost | Shelf", "Nail | Short | 9 | B", "Rope | Long | 4 | A"],
    ],
  ])("%s", async (_, edit, cells, rows) => {
    const out = await saved(PLAIN, flags, edit);
    expect(out.exit, out.text).toBe(0);
    const now = decided(out.file, "accept");
    expect(kept(now)).toEqual({ ...OWN, rows });
    expect(shaded(now)).toBe(cells);
    expect(out.text).not.toContain("saved as a new table");
    if (how === "tracked") expect(kept(decided(out.file, "reject"))).toEqual(FILE);
  });

  it("a column deleted under a merged cell, which narrows, and a row added", async () => {
    const out = await saved(SPANNED, flags, (rows) => [
      ...columns(without(1))(rows),
      "| Tape | 7 |",
    ]);
    expect(out.exit, out.text).toBe(0);
    const now = decided(out.file, "accept");
    expect(kept(now)).toEqual({
      ...OWN,
      rows: ["Item and size | Cost", "Rope | 4", "Nail | 9", "Tape | 7"],
    });
    if (how === "tracked") {
      const back = decided(out.file, "reject");
      expect(rowsIn(back)).toEqual(["Item and size | Cost", "Rope | Long | 4", "Nail | Short | 9"]);
      expect(back).toContain(MERGED);
    }
  });

  it("the first column deleted under a merged cell, whose words its line keeps", async () => {
    const out = await saved(SPANNED, flags, (rows) =>
      columns((cells, k) => without(k === 0 ? 1 : 0)(cells, k))(rows),
    );
    expect(out.exit, out.text).toBe(0);
    expect(rowsIn(decided(out.file, "accept"))).toEqual([
      "Item and size | Cost",
      "Long | 4",
      "Short | 9",
    ]);
  });

  it("a column added through a merged cell, which widens over it", async () => {
    const out = await saved(SPANNED, flags, columns(added(1, "⟨merged⟩", "Hemp", "Steel")));
    expect(out.exit, out.text).toBe(0);
    const now = decided(out.file, "accept");
    expect(rowsIn(now)).toEqual([
      "Item and size | Cost",
      "Rope | Hemp | Long | 4",
      "Nail | Steel | Short | 9",
    ]);
    expect(now).toContain('<w:gridSpan w:val="3"/>');
  });

  it("words typed in a merged cell's new place are refused with what to write", async () => {
    const out = await saved(SPANNED, flags, columns(added(1, "Kind", "Hemp", "Steel")));
    expect(out.exit).toBe(1);
    expect(out.text).toContain("write ⟨merged⟩ as cell 2 here");
    expect(out.text).toMatch(
      /write instead: \{\w+\} \| Item and size \| ⟨merged⟩ \| ⟨merged⟩ \| Cost \|/u,
    );
  });

  it("a column whose cell holds two paragraphs is deleted", async () => {
    const two = cell(par(run("Long")) + par(run("Thick")));
    const out = await saved(
      table(HEAD, row(words("Rope"), two, words("4")), NAILS),
      flags,
      columns(without(1)),
    );
    expect(out.exit, out.text).toBe(0);
    expect(kept(decided(out.file, "accept"))).toEqual({
      ...OWN,
      rows: ["Item | Cost", "Rope | 4", "Nail | 9"],
    });
  });
});

it("a row deleted with a column that cannot be waits with it", async () => {
  const theirs = `<w:ins w:id="90" ${HERS}>${run(" thin")}</w:ins>`;
  const rope = row(words("Rope"), cell(par(run("Long"), theirs)), words("4"));
  const out = await saved(table(HEAD, rope, NAILS), [], (rows) =>
    columns(without(1))(rows).slice(0, 2),
  );
  expect(out.exit).toBe(1);
  expect(out.text).toContain("Ines Tolvard's pending insertion");
  expect(out.text).not.toContain("is not in the paragraph");
  expect(bodyLines(out.file).filter(isRow)).toHaveLength(2);
  expect(rowsIn(decided(out.file, "accept"))).toHaveLength(3);
});
