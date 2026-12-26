// A table that runs onto a new page takes two rows there at least: a table a save writes or adds a row to keeps its
// row before the last with the last (Word's keep with next on that row's paragraphs); a new one of more than five rows
// keeps only that, not the whole table, which kept whole moves on and can leave much of a page empty; and
// [last rows kept] on a table's line asks for it. ao look names a page a table runs onto with one row of it alone, and
// a page left part empty because a table kept whole moved to the next.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLinesOf, wordPages } from "./page-lines.ts";
import { editBody, inserted, reopenedLines, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string, keep: boolean): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${keep ? "<w:pPr><w:keepNext/></w:pPr>" : ""}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;
const LONG = Array.from({ length: 12 }, () => "Woven rugs rest on the long rack overnight.").join(
  " ",
);

/** A weaving studio's loom log: a header row and `n` looms; `kept`: every row but the last keeps with the next. */
function studio(n: number, kept = false): string {
  const rows = [
    ["Loom", "Warp"],
    ...Array.from({ length: n }, (_, k) => [`Loom ${k + 1}`, `${900 + 10 * k} threads`]),
  ];
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
    .map((r, k) => `<w:tr>${r.map((t) => cell(t, kept && k < rows.length - 1)).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
  return wordFile(
    "Studio log.docx",
    [
      para("Loom log", "Heading1"),
      para("Each weave is logged here."),
      ...(n === 0 ? [] : [table]),
      para(LONG),
      para("Yarn store", "Heading1"),
      para("Bags of yarn sit by the door."),
    ].join(""),
  );
}

/** Whether each row of the saved file's table keeps with the next: every paragraph of the row does. */
function keeps(file: string): boolean[] {
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return [...table.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) => {
    const paras = [...m[0].matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)];
    return paras.length > 0 && paras.every((p) => p[0].includes("<w:keepNext/>"));
  });
}

/** Only row `k` of `n` keeps with the next. */
const onlyRow = (k: number, n: number): boolean[] => Array.from({ length: n }, (_, i) => i === k);

async function saved(file: string, edit: (lines: string[]) => string[]): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}

const newRows = (n: number): string[] => [
  "| Loom | Warp |",
  ...Array.from({ length: n }, (_, k) => `| Loom ${k + 1} | ${900 + 10 * k} threads |`),
];

describe("a new table", () => {
  it("of more than five rows keeps its last two rows together, not the whole table", async () => {
    const file = await saved(studio(0), inserted("Each weave is logged here.", ...newRows(7)));
    const k = keeps(file);
    // The header row may keep with the row under it; the rows between it and the last two keep with nothing.
    expect({ rows: k.length, between: k.slice(1, -2), pen: k.at(-2), last: k.at(-1) }).toEqual({
      rows: 8,
      between: Array.from({ length: 5 }, () => false),
      pen: true,
      last: false,
    });
  });

  it("taller than a page still keeps its last two rows together", async () => {
    const file = await saved(studio(0), inserted("Each weave is logged here.", ...newRows(60)));
    const k = keeps(file);
    expect({ between: k.slice(1, -2).some((x) => x), pen: k.at(-2), last: k.at(-1) }).toEqual({
      between: false,
      pen: true,
      last: false,
    });
  });
});

describe("a table the save changes", () => {
  it("keeps its row before the last with the last where a row is added among its rows, its other rows as they were", async () => {
    const file = await saved(studio(6), inserted("Loom 2 |", "| Loom 2b | 915 threads |"));
    expect(keeps(file)).toEqual(onlyRow(6, 8));
  });

  it("keeps the row before a row added at its end, and a new row added before the last", async () => {
    const one = await saved(studio(6), inserted("Loom 6 |", "| Loom 7 | 960 threads |"));
    expect(keeps(one)).toEqual(onlyRow(6, 8));
    const two = await saved(
      studio(6),
      inserted("Loom 6 |", "| Loom 7 | 960 threads |", "| Loom 8 | 970 threads |"),
    );
    expect(keeps(two)).toEqual(onlyRow(7, 9));
  });

  it("takes no keep where the save leaves its rows as they were", async () => {
    const file = await saved(studio(6), (lines) =>
      lines.map((l) => l.replace("Bags of yarn sit by the door.", "Bags of yarn sit by the sink.")),
    );
    expect(keeps(file)).toEqual(Array.from({ length: 7 }, () => false));
  });
});

describe("[last rows kept] on a table's line", () => {
  it("in place of [kept on one page] keeps only the row before the last with the last", async () => {
    const file = await saved(studio(6, true), (lines) =>
      lines.map((l) =>
        l.includes("⟦table") ? l.replace("kept on one page", "last rows kept") : l,
      ),
    );
    expect(keeps(file)).toEqual(onlyRow(5, 7));
    expect((await reopenedLines(file)).find((l) => l.includes("⟦table"))).toContain(
      "last rows kept",
    );
  });
});

/** A folder of one body file holding these lines. */
function folderOf(lines: readonly string[]): string {
  const folder = join(dirname(written("seed.txt", new Uint8Array())), "Studio.docx.ao");
  mkdirSync(folder, { recursive: true });
  writeFileSync(join(folder, "body.md"), lines.join("\n"));
  return folder;
}

const LOG = [
  "{ppppp1} # Loom log",
  "{ttttt1} ⟦table · 5 rows × 2 columns · header row · Table Grid⟧",
  "{rrrrr1} | Loom | Warp |",
  "{rrrrr2} | Loom 1 | 900 threads |",
  "{rrrrr3} | Loom 2 | 910 threads |",
  "{rrrrr4} | Loom 3 | 920 threads |",
  "{rrrrr5} | Loom 4 | 930 threads |",
  "{ppppp2} Weaving notes follow on Fridays.",
];

describe("ao look", () => {
  it("reads a table's rows of one shape on two pages as the body's, and a footer at one place on each as not", () => {
    // Each drawn line's foot as a share of the page's height: the rows sit at other places on each page.
    const pages = [
      {
        page: 1,
        lines: ["Loom log", "Loom 1", "900 threads", "Loom 2", "910 threads", "Page 1"],
        feet: [0.12, 0.5, 0.5, 0.53, 0.53, 0.95],
      },
      { page: 2, lines: ["Loom 3", "920 threads", "Page 2"], feet: [0.13, 0.13, 0.95] },
    ];
    expect(bodyLinesOf(pages)).toEqual([
      ["Loom log", "Loom 1", "900 threads", "Loom 2", "910 threads"],
      ["Loom 3", "920 threads"],
    ]);
  });

  it("names a page a table runs onto with one row of it alone under its repeated header row", () => {
    const lone = [
      ["Loom log", "Loom Warp", "Loom 1 900 threads", "Loom 2 910 threads", "Loom 3 920 threads"],
      ["Loom Warp", "Loom 4 930 threads", "Weaving notes follow on Fridays."],
    ];
    const said = wordPages(lone, [1, 2], folderOf(LOG)).breaks;
    expect(said.filter((s) => s.includes("alone"))).toEqual([
      'page 2: the table {ttttt1} under "Loom log" runs onto it with its last row alone, {rrrrr5}: [last rows kept] on its ⟦table⟧ line keeps its last two rows together.',
    ]);
    const two = [
      ["Loom log", "Loom Warp", "Loom 1 900 threads", "Loom 2 910 threads"],
      ["Loom Warp", "Loom 3 920 threads", "Loom 4 930 threads", "Weaving notes follow on Fridays."],
    ];
    expect(wordPages(two, [1, 2], folderOf(LOG)).breaks.filter((s) => s.includes("alone"))).toEqual(
      [],
    );
  });

  const rules = (table: string): string[] => [
    "{ppppp1} # Studio rules",
    "{ppppp2} Sweep the floor each evening.",
    "{ppppp3} # Warp schedule",
    `{ttttt1} ${table}`,
    "{rrrrr1} | Loom | Warp |",
    "{rrrrr2} | Loom 1 | 900 threads |",
    "{rrrrr3} | Loom 2 | 910 threads |",
    "{rrrrr4} | Loom 3 | 920 threads |",
    "{rrrrr5} | Loom 4 | 930 threads |",
    "{rrrrr6} | Loom 5 | 940 threads |",
    "{ppppp4} Ask the technician before each weave.",
  ];
  const pages = [
    ["Studio rules", "Sweep the floor each evening."],
    [
      "Warp schedule",
      "Loom Warp",
      "Loom 1 900 threads",
      "Loom 2 910 threads",
      "Loom 3 920 threads",
      "Loom 4 930 threads",
      "Loom 5 940 threads",
      "Ask the technician before each weave.",
    ],
  ];
  const KEPT = "[kept on one page] ⟦table · 6 rows × 2 columns · Table Grid⟧";
  const gaps = (table: string, feet: (number | null)[]): string[] =>
    wordPages(pages, [1, 2], folderOf(rules(table)), feet).breaks.filter((s) =>
      s.includes("of the way down"),
    );

  it("names a page left part empty because a table kept whole moved to the next, with the keep to take", () => {
    expect(gaps(KEPT, [0.42, 0.6])).toEqual([
      "page 1: its text ends 42% of the way down the page, since the table {ttttt1} under \"Warp schedule\", kept on one page, moved whole to page 2: [last rows kept] on its ⟦table⟧ line keeps its last two rows together in place of its whole keep, so the table starts on page 1.",
    ]);
  });

  it("names no such page where the page runs near its foot, or the table opening the next is not kept whole", () => {
    expect(gaps(KEPT, [0.86, 0.6])).toEqual([]);
    expect(gaps("⟦table · 6 rows × 2 columns · Table Grid⟧", [0.42, 0.6])).toEqual([]);
  });
});
