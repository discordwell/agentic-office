// What sets the rows of a new table apart where the document has no table to follow: its header row's words are bold on
// their shade, and a row that totals others, the last or one among them, is bold under a darker line, with the row that
// names what it adds up bold too. A table made after another of the document sets its total as that one's rows are set.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const text = (cell: string): string =>
  [...cell.matchAll(/<w:t[ >][^<]*|<w:t>([^<]*)/gu)].map((m) => m[0].replace(/^<[^>]*>/u, "")).join("");

interface Row {
  readonly label: string;
  /** Whether every run of the row is bold; whether any is. */
  readonly bold: "all" | "none" | "some";
  /** Whether every cell draws a line of its own above it. */
  readonly ruled: boolean;
}
/** The file's tables, row by row. */
function tablesOf(file: string): Row[][] {
  return [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((t) =>
    [...t[0].matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) => {
      const cells = [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((c) => c[0]);
      const runs = [...r[0].matchAll(/<w:r>[\s\S]*?<\/w:r>/gu)].map((m) => /<w:b\/>/u.test(m[0]));
      return {
        label: text(cells[0] ?? ""),
        bold: runs.every((b) => b) ? "all" : runs.some((b) => b) ? "some" : "none",
        ruled: cells.every((c) => /<w:tcBorders><w:top w:val="single"/u.test(c)),
      };
    }),
  );
}
async function saved(file: string, edit: (lines: string[]) => string[]): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
const plainRow = (label: string): Row => ({ label, bold: "none", ruled: false });

describe("a new table with nothing of the document's to follow", () => {
  const file = (): string => wordFile("Kiln costs.docx", para("What the kiln cost.") + para("Thanks."));

  it("has its header row bold, and its last row, a total, bold under a rule", async () => {
    const path = file();
    const receipt = await saved(
      path,
      inserted(
        "What the kiln cost.",
        "| Month | Firings | Gas |",
        "| April | 6 | 184.20 |",
        "| May | 9 | 251.75 |",
        "| Total | 15 | 435.95 |",
      ),
    );
    expect(tablesOf(path)).toEqual([
      [
        { label: "Month", bold: "all", ruled: false },
        plainRow("April"),
        plainRow("May"),
        { label: "Total", bold: "all", ruled: true },
      ],
    ]);
    expect(receipt).toMatch(/its header row is shaded [0-9A-F]{6} and bold; its total row is bold/u);
  });

  it("has the totals among its rows bold, and the row that names what each adds up", async () => {
    const path = file();
    await saved(
      path,
      inserted(
        "What the kiln cost.",
        "| Line | Plan | Spent |",
        "| Firing | | |",
        "| Gas | 400 | 435 |",
        "| Shelves | 90 | 88 |",
        "| Total firing | 490 | 523 |",
        "| Clay | | |",
        "| Stoneware | 210 | 190 |",
        "| Porcelain | 120 | 135 |",
        "| Total clay | 330 | 325 |",
        "| Left over | 80 | 52 |",
      ),
    );
    expect(tablesOf(path)[0]).toEqual([
      { label: "Line", bold: "all", ruled: false },
      { label: "Firing", bold: "all", ruled: false },
      plainRow("Gas"),
      plainRow("Shelves"),
      { label: "Total firing", bold: "all", ruled: true },
      { label: "Clay", bold: "all", ruled: false },
      plainRow("Stoneware"),
      plainRow("Porcelain"),
      { label: "Total clay", bold: "all", ruled: true },
      plainRow("Left over"),
    ]);
  });

  it.each([
    ["German", "Summe"],
    ["French", "Total général"],
    ["Dutch", "Totaal"],
    ["Polish", "Razem"],
  ])("knows a total by its %s label", async (_, label) => {
    const path = file();
    await saved(
      path,
      inserted("What the kiln cost.", "| Ofen | Gas |", "| 1 | 18,40 |", "| 2 | 25,10 |", `| ${label} | 43,50 |`),
    );
    expect(tablesOf(path)[0]?.at(-1)).toEqual({ label, bold: "all", ruled: true });
  });

  it.each([
    ["a last row that is no total", "| Item | Pots |", "| Bowls | 12 |", "| Mugs | 9 |", "| Jugs | 7 |"],
    ["a last row whose label only holds the word", "| Item | Pots |", "| Bowls | 12 |", "| Mugs | 9 |", "| Sum insured | 7 |"],
    ["a total with no figure", "| Item | Pots |", "| Bowls | 12 |", "| Mugs | 9 |", "| Total | see the ledger |"],
  ])("leaves %s as the rows above it", async (_, ...rows) => {
    const path = file();
    await saved(path, inserted("What the kiln cost.", ...rows));
    expect(tablesOf(path)[0]?.at(-1)).toMatchObject({ bold: "none", ruled: false });
  });

  it("whose line says that no row is a header sets its total apart alone", async () => {
    const path = file();
    const receipt = await saved(
      path,
      inserted("What the kiln cost.", "[no header row] ⟦table⟧", "| April | 6 |", "| May | 9 |", "| Total | 15 |"),
    );
    expect((tablesOf(path)[0] ?? []).map((r) => r.bold)).toEqual(["none", "none", "all"]);
    expect(receipt).not.toContain("its header row is");
  });

  it("whose line names Word's plain grid is finished the same", async () => {
    const path = file();
    await saved(
      path,
      inserted("What the kiln cost.", "[Table Grid] ⟦table⟧", "| Month | Firings |", "| April | 6 |", "| May | 9 |", "| Total | 15 |"),
    );
    expect((tablesOf(path)[0] ?? []).map((r) => r.bold)).toEqual(["all", "none", "none", "all"]);
  });

  it("shows the bold words in the folder, where taking the marks off takes the bold off", async () => {
    const path = file();
    await saved(path, inserted("What the kiln cost.", "| Month | Firings |", "| April | 6 |", "| May | 9 |", "| Total | 15 |"));
    const total = bodyLines(path).find((l) => l.includes("Total")) ?? "";
    expect(total).toContain("**Total**");
    await saved(path, (ls) => ls.map((l) => (l === total ? l.replaceAll("**", "") : l)));
    expect(tablesOf(path)[0]?.at(-1)?.bold).toBe("none");
  });
});

describe("a new table made after one of the document's", () => {
  const cell = (words: string, bold: boolean): string =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t>${words}</w:t></w:r></w:p></w:tc>`;
  const table = (rows: readonly (readonly [readonly string[], boolean])[]): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
      .map(
        ([r, bold], i) =>
          `<w:tr>${i === 0 ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${r.map((t) => cell(t, bold)).join("")}</w:tr>`,
      )
      .join("")}</w:tbl>`;
  const NEW = ["| Month | Firings |", "| April | 6 |", "| May | 9 |", "| Total | 15 |"];

  it.each([
    ["whose heads are bold sets its total bold too", true, null, "all"],
    ["whose heads are plain leaves its total plain", false, null, "none"],
    ["whose total is plain leaves its total plain", true, false, "none"],
  ] as const)("%s", async (_, head, total, want) => {
    const rows: (readonly [readonly string[], boolean])[] = [
      [["Glaze", "Jars"], head],
      [["Ash", "4"], false],
      [["Tin", "3"], false],
      ...(total === null ? [] : [[["Total", "7"], total] as const]),
    ];
    const path = wordFile("Kiln costs.docx", para("Glazes.") + table(rows) + para("Firings.") + para("Thanks."));
    await saved(path, inserted("Firings.", ...NEW));
    expect(tablesOf(path)[1]?.at(-1)?.bold).toBe(want);
  });
});
