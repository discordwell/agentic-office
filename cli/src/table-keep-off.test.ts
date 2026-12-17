// The keep a save gives a table the agent added a row to, its last two rows kept together, is said in the receipt in
// one line; a table the save did not write keeps its line; and a keep the agent takes off its table's line is written,
// named, and stays off through the saves after it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
const SEEDS = ["Runner beans", "Chard", "Leeks", "Parsnips", "Kale", "Shallots"];

/** A seed swap's log: its seeds and who took them, then its plot rota, each a table, and a closing line. */
function seedSwap(): string {
  return wordFile(
    "Seed swap.docx",
    [
      para("Seed swap", "Heading1"),
      para("Packets are logged at the shed."),
      table([["Seed", "Taken by"], ...SEEDS.map((s, k) => [s, `Plot ${k + 1}`])]),
      para("The rota for the water butts."),
      table([
        ["Week", "Plot"],
        ["First", "Plot 2"],
        ["Second", "Plot 5"],
      ]),
      para("Swaps close at the end of March."),
    ].join(""),
  );
}

/** Whether each row of the saved file's first table keeps with the next: every paragraph of the row does. */
function keeps(file: string): boolean[] {
  const first = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return [...first.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) => {
    const paras = [...m[0].matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)];
    return paras.length > 0 && paras.every((p) => p[0].includes("<w:keepNext/>"));
  });
}
/** Whether each of `n` rows keeps with the next: none, or only the row before the last. */
const none = (n: number): boolean[] => Array.from({ length: n }, () => false);
const pen = (n: number): boolean[] => none(n).map((_, k) => k === n - 2);
/** The seed table's lines with a new row after its last: a save that adds a row keeps the table. */
const added = (seed: string, plot: string) => (lines: string[]) =>
  lines.flatMap((l) => (l.includes("| Shallots |") ? [l, `| ${seed} | ${plot} |`] : [l]));

/** The folder's ⟦table⟧ lines, and the line number of the first. */
function tableLines(file: string): { readonly lines: string[]; readonly first: number } {
  const all = bodyLines(file);
  return {
    lines: all.filter((l) => l.includes("⟦table")),
    first: all.findIndex((l) => l.includes("⟦table")) + 1,
  };
}

async function save(file: string): Promise<string[]> {
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text.split("\n");
}

describe("a save that adds a row to a table", () => {
  it("says the keep it gives the table in one line, and leaves the line of a table it did not write as it was", async () => {
    const file = seedSwap();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const before = tableLines(file);
    editBody(file, added("Pumpkin", "Plot 7"));
    const said = await save(file);
    const after = tableLines(file);
    expect({
      keeps: keeps(file),
      said: said.filter((l) => l.includes("last two rows")),
      rota: after.lines[1],
    }).toEqual({
      keeps: pen(8),
      said: [
        `- note: body.md line ${after.first}: the table now keeps its last two rows together, so no page starts with its last row alone; take [last rows kept] or [kept on one page] off its line to undo it.`,
      ],
      rota: before.lines[1],
    });
  });
});

describe("a keep taken off a table's line", () => {
  it("is written and named, and a later save that adds a row to the table does not keep it again", async () => {
    const file = seedSwap();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, added("Pumpkin", "Plot 7"));
    await save(file);
    const head = tableLines(file).lines[0] ?? "";
    expect(head).toContain("last rows kept");
    editBody(file, (lines) =>
      lines.map((l) =>
        l === head ? l.replace("last rows kept · ", "").replace("[last rows kept] ", "") : l,
      ),
    );
    const off = await save(file);
    const offKeeps = keeps(file);
    const offLine = tableLines(file).lines[0] ?? "";
    editBody(file, added("Garlic", "Plot 8"));
    const later = await save(file);
    expect({
      off: off.filter((l) => l.includes("kept")),
      offKeeps,
      offLine: offLine.includes("kept"),
      later: later.filter((l) => l.includes("kept")),
      laterKeeps: keeps(file),
    }).toEqual({
      off: [expect.stringContaining("1 row no longer kept with the next") as unknown],
      offKeeps: none(8),
      offLine: false,
      later: [],
      laterKeeps: none(9),
    });
  });
});
