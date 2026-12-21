// ao new <file.docx> --from <file.pdf> on PDFs whose tables are known (testing/from-pdf): ledger.pdf, untagged and
// tagged, a table with no rules whose label wraps to a second line beside figures centred on the two, whose figures
// stand close together, with an empty cell; table.pdf, a ruled table. Each table is a table in the Word file: a row
// line a row of the PDF, its cells' words the PDF's cells' words, the wrapped label one cell and the empty cell empty.
// The receipt counts the tables. A ruled table one of whose lines runs across its columns is no grid ao can read: it
// is written a row a paragraph, its cells apart by tabs, and the receipt says so for that table and its page.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies, written } from "./testing/files.ts";
import { FROM_PDF, fromPdfFixture } from "./testing/from-pdf.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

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

/** The rows a fixture's lines hold, as written in it. */
const truthRows = (name: string): string[][] =>
  readFileSync(join(FROM_PDF, name), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("| "))
    .map(cellsOf);

/** ao new --from on a fixture: its answer and its body's lines. */
async function made(pdfName: string): Promise<{ text: string; exit: number; body: string[] }> {
  const { pdf, docx } = fromPdfFixture(pdfName);
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  return { ...out, body: out.exit === 0 ? bodyLines(docx).filter((l) => l !== "") : [] };
}

/** The tables of a body: each ⟦table⟧ line and its row lines' cells. */
function tablesOf(body: readonly string[]): { line: string; rows: string[][] }[] {
  const out: { line: string; rows: string[][] }[] = [];
  for (const l of body) {
    const content = l.replace(/^\{[0-9a-z]{6}\} /u, "").replace(HEIGHT_LEAD, "");
    if (content.includes("⟦table")) out.push({ line: content, rows: [] });
    else if (content.startsWith("| ")) out.at(-1)?.rows.push(cellsOf(content));
  }
  return out;
}

describe.each(["ledger.pdf", "ledger-tagged.pdf"])("%s: a table with no rules", (name) => {
  it(
    "makes its rows the PDF's, the wrapped label one cell beside its figures, figures set close apart, the empty cell empty",
    async () => {
      const m = await made(name);
      expect(m.exit, m.text).toBe(0);
      const [head, ...rest] = truthRows("ledger.txt");
      // The head row the PDF repeats on its next page is no row of the table's own.
      const rows = tablesOf(m.body)
        .flatMap((t) => t.rows)
        .filter((r, k) => k === 0 || r.join() !== head?.join());
      expect(rows).toEqual([head, ...rest]);
      expect(rows).toContainEqual(["Pond liner by the north gate, with its edging stones and pump", "900.00", "1,184.40", "(284.40)"]);
      expect(rows).toContainEqual(["Boundary fence, half the cost", "12,340.00", "11,975.00", "365.00"]);
      expect(rows).toContainEqual(["Notice board", "95.00", "", "95.00"]);
      expect(m.body.filter((l) => /stones and pump|11,975\.00/u.test(l) && !l.includes(" | "))).toEqual([]);
    },
    MS,
  );
});

describe("table.pdf: a ruled table", () => {
  it("makes one table of the PDF's rows, its first row its header row, and the receipt counts it", async () => {
    const m = await made("table.pdf");
    expect(m.text.split("\n")[0]).toBe(
      "table.docx: made from table.pdf (1 page): a title, 4 headings, 5 paragraphs, no lists, 1 table.",
    );
    expect(m.text).not.toContain("rebuild it as a table");
    const tables = tablesOf(m.body);
    expect(tables.map((t) => t.rows)).toEqual([truthRows("table.txt")]);
    expect(tables[0]?.line).toMatch(/⟦table · 5 rows × 4 columns · header row/u);
  }, MS);
});

/** A Letter page with a ruled table of three columns whose third row's sentence runs across them. */
function crossed(): Uint8Array {
  const cols = [72, 200, 330, 460];
  const rows = [
    ["Day", "Room", "Hours"],
    ["Monday", "North hall", "9 to 5"],
    ["Tuesday closed all day for a floor to be laid", "", ""],
    ["Wednesday", "South hall", "10 to 4"],
  ];
  const ops: string[] = [];
  rows.forEach((cells, r) => {
    const top = 700 - r * 20;
    ops.push(`q 0.5 w 0 G 72 ${top - 20} 388 20 re S Q`);
    cells.forEach((text, c) => {
      if (text !== "") ops.push(`BT /F 10 Tf ${(cols[c] ?? 0) + 4} ${top - 14} Td (${text}) Tj ET`);
    });
  });
  for (const x of cols.slice(1, -1)) ops.push(`q 0.5 w 0 G ${x} 620 m ${x} 700 l S Q`);
  ops.push("BT /F 10 Tf 72 580 Td (The rooms are booked through the office.) Tj ET");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> >>",
    stream("", ops.join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);
}

describe("a ruled table whose line runs across its columns", () => {
  it("writes it a row a paragraph, its cells apart by tabs, and says so with its page", async () => {
    const pdf = written("Rooms.pdf", crossed());
    const docx = pdf.replace(/\.pdf$/u, ".docx");
    const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain(
      "The table on page 1 (4 rows) is not a table in the Word file: its words do not line up into columns ao can read with confidence, so it is written as paragraphs, a row a paragraph, its cells apart by tabs.",
    );
    const body = bodyLines(docx);
    expect(body.some((l) => l.includes("⟦table"))).toBe(false);
    expect(body.some((l) => l.includes("Monday⇥North hall⇥9 to 5"))).toBe(true);
  }, MS);
});
