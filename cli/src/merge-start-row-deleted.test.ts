// A table row whose first cell starts a vertical merge, deleted: the merge restarts in the row below it, and the cell
// above that row, a head cell across two columns, stays as it was, directly or tracked, in a table at the top or in a
// cell. Every change of the tracked save accepted is the direct save; every one rejected is the file before.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, copied, editBody, removeCopies } from "./testing/files.ts";
import { nestedTables } from "./testing/nested.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (s: string): string =>
  s === "" ? "<w:p/>" : `<w:p><w:r><w:t xml:space="preserve">${s}</w:t></w:r></w:p>`;
const tc = (inner: string, w: number, extra = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${extra}</w:tcPr>${inner}</w:tc>`;
const grid = (n: number, w: number): string =>
  `<w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${w}"/>`.repeat(n)}</w:tblGrid>`;

/** A head cell across two columns, a row whose first cell starts a merge down, the row it goes on to, a last row. */
const MERGED =
  `<w:tbl>${grid(3, 1400)}` +
  `<w:tr>${tc(para("Term one"), 2800, '<w:gridSpan w:val="2"/>')}${tc(para("Room"), 1400)}</w:tr>` +
  `<w:tr>${tc(para("Tuesday"), 1400, '<w:vMerge w:val="restart"/>')}${tc(para("Clay"), 1400)}${tc(para("Hall"), 1400)}</w:tr>` +
  `<w:tr>${tc(para(""), 1400, "<w:vMerge/>")}${tc(para("Kilns"), 1400)}${tc(para("Yard"), 1400)}</w:tr>` +
  `<w:tr>${tc(para("Thursday"), 1400)}${tc(para("Wheels"), 1400)}${tc(para("Barn"), 1400)}</w:tr></w:tbl>`;

const PLACES = {
  "at the top": (): string =>
    wordFile("Studio.docx", [para("Studio hours"), MERGED, para("Ask the warden.")].join("")),
  "in a cell": (): string =>
    wordFile(
      "Studio.docx",
      [
        para("Two groups share the studio."),
        `<w:tbl>${grid(2, 4500)}<w:tr>${tc(para("First group"), 4500)}${tc(para("Second group"), 4500)}</w:tr>` +
          `<w:tr>${tc(MERGED + para("Bring an apron."), 4500)}${tc(para("Ask the warden."), 4500)}</w:tr></w:tbl>`,
        para("The studio shuts in August."),
      ].join(""),
    ),
} as const;

/** The merged table's XML: the body's first table, or the first table in a cell. */
const merged = (file: string, nested: boolean): string =>
  nested ? (nestedTables(file, 2)[0] ?? "") : (/<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "");
/** The table's first cell: the head cell across two columns. */
const head = (table: string): string => /<w:tc>[\s\S]*?<\/w:tc>/u.exec(table)?.[0] ?? "";
const MARKS =
  /<w:(ins|del|cellIns|cellDel|cellMerge|tblGridChange|\w+PrChange)\b[^>]*>/gu;

const deleteStart = (ls: string[]): string[] => ls.filter((l) => !l.includes("| Tuesday |"));

async function saved(file: string, track: boolean): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, deleteStart);
  const out = await runAo(track ? ["save", file, "--track"] : ["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

/** The tracked save, then every change of the session's turned to `choice` and saved. */
async function decided(made: string, choice: "accept" | "reject", nested: boolean) {
  const file = copied(made, `${choice}.docx`);
  await saved(file, true);
  const tracked = merged(file, nested);
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*↳ your )pending /u, `$1${choice} `)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  const left = bodyLines(file).filter((l) => /^\s*↳ your /u.test(l));
  return { tracked, table: merged(file, nested), left };
}

describe("a row whose first cell starts a vertical merge, deleted", () => {
  for (const [where, make] of Object.entries(PLACES)) {
    const nested = where === "in a cell";
    it(`leaves the head cell above as it was, in a table ${where}, directly`, async () => {
      const made = make();
      const was = head(merged(made, nested));
      const file = copied(made, "direct.docx");
      await saved(file, false);
      expect(head(merged(file, nested))).toBe(was);
    });

    it(`leaves the head cell above as it was, in a table ${where}, tracked, and deciding all is sound`, async () => {
      const made = make();
      const before = merged(made, nested);
      const direct = copied(made, "direct.docx");
      await saved(direct, false);
      const accepted = await decided(made, "accept", nested);
      expect(head(accepted.tracked)).toBe(head(before));
      expect({ marks: accepted.table.match(MARKS) ?? [], left: accepted.left }).toEqual({
        marks: [],
        left: [],
      });
      expect(accepted.table).toBe(merged(direct, nested));
      const rejected = await decided(made, "reject", nested);
      expect({ marks: rejected.table.match(MARKS) ?? [], left: rejected.left }).toEqual({
        marks: [],
        left: [],
      });
      expect(rejected.table).toBe(before);
    });
  }
});
