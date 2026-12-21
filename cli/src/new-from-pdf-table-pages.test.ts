// ao new <file.docx> --from <file.pdf> on ledger.pdf and its tagged drawing (testing/from-pdf, its lines in
// ledger.txt): a table that runs over a page end, the PDF repeating its head row at the top of the next page (in the
// tagged drawing as that page's artifact, apart from the table): the Word file holds one table of the PDF's rows, its
// head row once and marked as the table's header row, which Word repeats on each page; the receipt counts one table,
// and no word of the repeated head row is a heading or a paragraph of its own.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { FROM_PDF, fromPdfFixture } from "./testing/from-pdf.ts";

const MS = 120_000;

afterAll(removeCopies);

/** A row line's own height before its first "|", [height …], which is no cell's. */
const HEIGHT_LEAD = /^\[height [^\]]*\] (?=\| )/u;

/** A row line's cells' words, their look in [ ] and their bold marks left out. */
const cellsOf = (line: string): string[] =>
  line
    .replace(/^\{[0-9a-z]{6}\} /u, "")
    .replace(HEIGHT_LEAD, "")
    .replace(/^\| | \|$/gu, "")
    .split(" | ")
    .map((c) => c.replace(/^\[[^\]]*\] ?/u, "").replace(/\*\*/gu, "").trim());

const TRUTH = readFileSync(join(FROM_PDF, "ledger.txt"), "utf8")
  .split("\n")
  .filter((l) => l.startsWith("| "))
  .map(cellsOf);

describe.each(["ledger.pdf", "ledger-tagged.pdf"])("%s: a table over a page end", (name) => {
  it("is one table, its head row once and its header row, and the receipt counts one", async () => {
    const { pdf, docx } = fromPdfFixture(name);
    const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
    expect(out.exit, out.text).toBe(0);
    expect(out.text.split("\n")[0]).toBe(
      `${name.replace(".pdf", ".docx")}: made from ${name} (2 pages): a title, 2 headings, 4 paragraphs, no lists, 1 table.`,
    );
    const body = bodyLines(docx).map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, "").replace(HEIGHT_LEAD, ""));
    const tables = body.filter((l) => l.includes("⟦table"));
    expect(tables).toHaveLength(1);
    expect(tables[0]).toMatch(/⟦table · 38 rows × 4 columns · header row\b/u);
    expect(body.filter((l) => l.startsWith("| ")).map(cellsOf)).toEqual(TRUTH);
    expect(body.filter((l) => /^(?:#+ )?(?:Item|Budget|Spent|Left)$/u.test(l))).toEqual([]);
  }, MS);
});
