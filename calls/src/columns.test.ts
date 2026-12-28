// Columns put into tables and taken out by their number, also where rows have joined cells, leave out the first or the
// last columns, or end before the others: what a row's own line cannot say.
import { expect, test } from "vitest";
import type { Edit } from "./index.ts";
import { changed, decided, linesOf, named, refused, texts } from "./testing/calls.ts";
import { para, partOf, run, textBox, word } from "./testing/word.ts";

const cell = (words: string, props = "", width = 2000): string => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${props}</w:tcPr>${para(run(words))}</w:tc>`;
const row = (cells: string, props = ""): string => `<w:tr>${props === "" ? "" : `<w:trPr>${props}</w:trPr>`}${cells}</w:tr>`;
const table = (columns: number, ...rows: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows.join("")}</w:tbl>`;
const span = (n: number): string => `<w:gridSpan w:val="${n}"/>`;
const [START, ON] = ['<w:vMerge w:val="restart"/>', "<w:vMerge/>"];
const fares = word(
  table(
    3,
    row(cell("Fares", span(3), 6000)),
    row(cell("Boat") + cell("Day") + cell("Night")),
    row(cell("Skua", START) + cell("free", span(2), 4000)),
    row(cell("", ON) + cell("4") + cell("6")),
    row(cell("Tern") + cell("5"), '<w:gridAfter w:val="1"/><w:wAfter w:w="2000" w:type="dxa"/>'),
    row(cell("7") + cell("9"), '<w:gridBefore w:val="1"/><w:wBefore w:w="2000" w:type="dxa"/>'),
  ) + para(run("End")),
);
const rowsOf = async (file: Uint8Array): Promise<string[]> => (await texts(file)).filter((t) => t.startsWith("|"));

const CASES: readonly (readonly [string, (line: string) => Edit, readonly string[]])[] = [
  [
    "one in the middle",
    (line) => ({ columnAfter: line, column: 2, values: [null, "Noon", null, "5", "6", "8"] }),
    ["| Fares | ⟨merged⟩ | ⟨merged⟩ | ⟨merged⟩ |", "| Boat | Day | Noon | Night |", "| Skua | free | ⟨merged⟩ | ⟨merged⟩ |", "| ⟨merged above⟩ | 4 | 5 | 6 |", "| Tern | 5 | 6 |", "| 7 | 8 | 9 |"],
  ],
  [
    "one before the first",
    (line) => ({ columnAfter: line, column: 0, values: ["", "No.", "1", "2", "3", null] }),
    ["|  | Fares | ⟨merged⟩ | ⟨merged⟩ |", "| No. | Boat | Day | Night |", "| 1 | Skua | free | ⟨merged⟩ |", "| 2 | ⟨merged above⟩ | 4 | 6 |", "| 3 | Tern | 5 |", "| 7 | 9 |"],
  ],
  [
    "one after the last",
    (line) => ({ columnAfter: line, column: 3, values: ["", "Group", "", "20", null, "30"] }),
    ["| Fares | ⟨merged⟩ | ⟨merged⟩ |  |", "| Boat | Day | Night | Group |", "| Skua | free | ⟨merged⟩ |  |", "| ⟨merged above⟩ | 4 | 6 | 20 |", "| Tern | 5 |", "| 7 | 9 | 30 |"],
  ],
  ["the first one out", (line) => ({ removeColumn: line, column: 1 }), ["| Fares | ⟨merged⟩ |", "| Day | Night |", "| free | ⟨merged⟩ |", "| 4 | 6 |", "| 5 |", "| 7 | 9 |"]],
  ["the last one out", (line) => ({ removeColumn: line, column: 3 }), ["| Fares | ⟨merged⟩ |", "| Boat | Day |", "| Skua | free |", "| ⟨merged above⟩ | 4 |", "| Tern | 5 |", "| 7 |"]],
];
for (const [name, edit, rows] of CASES)
  test(`${name}: every row gets it, grows or stays, and one decision on the table's line takes it back`, async () => {
    const line = await named(fares, "⟦table");
    const direct = await changed(fares, [edit(line)]);
    expect(await rowsOf(direct.file)).toEqual(rows);
    expect(direct.changes.every((c) => c.edit === 0)).toBe(true);
    const told = new Set(direct.changes.map((c) => c.now));
    const before = await rowsOf(fares);
    expect(rows.filter((r, k) => r !== before[k] && !told.has(r))).toEqual([]);
    const tracked = await changed(fares, [edit(await named(fares, "| Boat"))], { tracked: true });
    const whole = tracked.changes.find((c) => c.oldLine === line)?.pending ?? "";
    expect(await texts((await changed(tracked.file, [{ reject: whole }])).file)).toEqual(await texts(fares));
    expect(await texts((await changed(tracked.file, [{ accept: whole }])).file)).toEqual(await texts(direct.file));
  });

test("a row that leaves columns out leaves out the new one too, with the width that stands for them", async () => {
  const { file } = await changed(fares, [{ columnAfter: await named(fares, "⟦table"), column: 0, values: ["", "", "", "", "", null] }]);
  const xml = partOf(file);
  const grid = [...xml.matchAll(/<w:gridCol w:w="(\d+)"/gu)].map((m) => Number(m[1]));
  expect(xml).toContain(`<w:gridBefore w:val="2"/><w:wBefore w:w="${(grid[0] ?? 0) + (grid[1] ?? 0)}" w:type="dxa"/>`);
});

test("a column beside a cell in a content control stands outside it, and no row is lost with its first cell", async () => {
  const held = `<w:sdt><w:sdtPr><w:id w:val="5"/><w:text/></w:sdtPr><w:sdtContent>${cell("Skua")}</w:sdtContent></w:sdt>`;
  const file = word(table(2, row(cell("Boat") + held), row(cell("Day") + cell("4"))) + para(run("End")));
  const line = await named(file, "⟦table");
  const wide = await changed(file, [{ columnAfter: line, column: 2, values: ["x", "y"] }]);
  expect(await rowsOf(wide.file)).toEqual(['| Boat | ⟦control "Skua"⟧ | x |', "| Day | 4 | y |"]);
  for (const tracked of [false, true]) {
    const r = await changed(file, [{ removeColumn: line, column: 1 }], { tracked });
    expect(await rowsOf(tracked ? await decided(r.file, "accept") : r.file)).toEqual(['| ⟦control "Skua"⟧ |', "| 4 |"]);
  }
});

test("columns come and go beside other edits of the table, words as they are typed", async () => {
  const boat = await named(fares, "| Boat");
  const r = await changed(fares, [
    { columnAfter: boat, column: 1, values: [null, "5 * 3 * 2", "a", "", "b", "c"] },
    { removeColumn: boat, column: 3 },
    { line: boat, text: "| Ship | Day | Night |" },
    { comment: boat, on: "Ship", text: "Or boat?" },
  ]);
  expect((await rowsOf(r.file))[1]).toBe("| Ship | 5 \\* 3 \\* 2 | Day |".replaceAll("\\*", "*"));
  expect(r.changes.find((c) => c.oldLine === boat && c.kind === "text")).toMatchObject({ edit: 2, edits: [0, 1, 2] });
  expect((await linesOf(r.file)).flatMap((l) => l.comments.map((c) => c.on))).toEqual(["Ship"]);
});

test("a column edit that cannot be says which row stops it and what to give", async () => {
  const line = await named(fares, "⟦table");
  const why = async (edit: Edit): Promise<(string | undefined)[]> => (await refused(fares, [edit])).refused.flatMap((r) => [r.code, /The (?:row|table) \S+ (?:has|have)[^,:]*/u.exec(r.said)?.[0].replace(/ \S{6} /u, " ")]);
  const words = ["a", "b", "c", "d", "e", "f"];
  expect(await why({ columnAfter: line, column: 1, values: words })).toEqual(["cell_joined", "The row has a cell joined across that place"]);
  expect(await why({ columnAfter: line, column: 1, values: ["a"] })).toEqual(["values_count", "The table has 6 rows in the file given"]);
  expect(await why({ removeColumn: line, column: 4 })).toEqual(["column_unknown", "The table has 3 columns"]);
  expect((await why({ removeColumn: await named(fares, "End"), column: 1 }))[0]).toBe("no_table");
  const alone = word(table(2, row(cell("a") + cell("b")), row(cell("c"), '<w:gridAfter w:val="1"/>')) + para(run("End")));
  expect((await refused(alone, [{ removeColumn: await named(alone, "⟦table"), column: 1 }])).refused[0]?.code).toBe("row_emptied");
});

const boats = word(table(4, row(cell("Boat") + cell("Day") + cell("Night") + cell("Week")), row(cell("Skua") + cell("4") + cell("6") + cell("20")), row(cell("Tern", span(2), 4000) + cell("8") + cell("30"))) + para(run("End")));

test("a struck column is none of those counted, in a later call and in the same one", async () => {
  const line = await named(boats, "⟦table");
  const struck = (await changed(boats, [{ removeColumn: line, column: 2 }], { tracked: true })).file;
  expect(await rowsOf(struck)).toEqual(["| Boat | Night | Week |", "| Skua | 6 | 20 |", "| Tern | 8 | 30 |"]);
  const [head, ...rest] = (await linesOf(struck)).map((l) => l.pending.filter((p) => p.kind === "deletion").map((p) => p.text));
  expect([head, ...rest]).toEqual([[], ["Day"], ["4"], [], []]);
  const now = await named(struck, "⟦table");
  expect(await rowsOf((await changed(struck, [{ removeColumn: now, column: 3 }])).file)).toEqual(["| Boat | Night |", "| Skua | 6 |", "| Tern | 8 |"]);
  expect((await rowsOf((await changed(struck, [{ columnAfter: now, column: 2, values: ["x", "y", "z"] }])).file))[2]).toBe("| Tern | 8 | z | 30 |");
  const both: Edit[] = [{ removeColumn: line, column: 1 }, { removeColumn: line, column: 2 }];
  const direct = await changed(boats, both);
  expect(await rowsOf(direct.file)).toEqual(["| Night | Week |", "| 6 | 20 |", "| 8 | 30 |"]);
  const tracked = await changed(boats, both, { tracked: true });
  expect(partOf(await decided(tracked.file, "accept")).match(/<w:tcW [^>]*>/gu)).toEqual(partOf(direct.file).match(/<w:tcW [^>]*>/gu));
});

test("a column put in while another is pending is decided with it, and a note says so", async () => {
  const first = await changed(boats, [{ columnAfter: await named(boats, "⟦table"), column: 0, values: ["1", "2", "3"] }], { tracked: true });
  const line = await named(first.file, "⟦table");
  for (const edit of [{ columnAfter: line, column: 5, values: ["", "", ""] }, { removeColumn: line, column: 5 }] satisfies Edit[]) {
    const second = await changed(first.file, [edit], { tracked: true });
    expect(second.notes.map((n) => n.code)).toEqual(["decided_together"]);
    const pending = second.changes.find((c) => c.oldLine === line)?.pending ?? "";
    expect(await texts((await changed(second.file, [{ reject: pending }])).file)).toEqual(await texts(boats));
  }
});

test("words for a new column go to the rows as the file had them, wherever the call puts those", async () => {
  const line = await named(boats, "⟦table");
  for (const tracked of [false, true]) {
    const { file, changes } = await changed(boats, [
      { move: await named(boats, "| Tern"), after: line },
      { after: await named(boats, "| Skua"), text: "| Gull | 1 | 2 | 3 |" },
      { columnAfter: line, column: 4, values: ["Pier", "North", "South"] },
    ], { tracked });
    expect(await rowsOf(file)).toEqual(["| Tern | ⟨merged⟩ | 8 | 30 | South |", "| Boat | Day | Night | Week | Pier |", "| Skua | 4 | 6 | 20 | North |", "| Gull | 1 | 2 | 3 |  |"]);
    expect(changes.filter((c) => c.edit === 0).map((c) => c.kind)).toEqual(["moved"]);
  }
  const less = await changed(boats, [{ remove: await named(boats, "| Boat") }, { removeColumn: line, column: 4 }]);
  expect(await rowsOf(less.file)).toEqual(["| Skua | 4 | 6 |", "| Tern | ⟨merged⟩ | 8 |"]);
});

test("a table whose grid leaves columns out gets them, and one without a grid gets it after its properties", async () => {
  for (const grid of ["", '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>']) {
    const file = word(table(2, row(cell("a") + cell("b"))).replace(/<w:tblGrid>.*?<\/w:tblGrid>/u, grid) + para(run("End")));
    const xml = partOf((await changed(file, [{ columnAfter: await named(file, "⟦table"), column: 2, values: ["c"] }])).file);
    expect(xml).toMatch(/<\/w:tblPr><w:tblGrid>(?:<w:gridCol w:w="[1-9]\d+"\/>){3}<\/w:tblGrid>/u);
    expect(xml).not.toMatch(/<w:tcW w:w="0"/u);
  }
});

test("a column taken out beside a header's picture can be decided", async () => {
  const logo = `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${textBox(para(run("Logo")))}</w:p></w:tc>`;
  const file = word(para(run("End")), { header: table(2, row(logo + cell("Heron Yard"))) + para("") });
  const line = (await linesOf(file)).find((l) => l.text.includes("⟦table"))?.line ?? "";
  const tracked = await changed(file, [{ removeColumn: line, column: 2 }], { tracked: true });
  expect(await texts(await decided(tracked.file, "reject"))).toEqual(await texts(file));
  expect(partOf(await decided(tracked.file, "accept"), "/word/header1.xml")).not.toContain("Heron Yard");
});
