// A page's running line may grow up to the page's number beside it, also on a page whose other lines all end before it.
// Beside a column of text a line still runs no further than the lines of its own column.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const HELVETICA = "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
const at = (x: number, y: number, size: number, text: string): string => `BT /F1 ${size} Tf ${x} ${y} Td (${text}) Tj ET`;
const page = (lines: readonly string[]): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", lines.join("\n")),
    HELVETICA,
  ]);

async function reworded(name: string, bytes: Uint8Array, from: string, to: string): Promise<{ readonly out: string; readonly md: string }> {
  const file = written(name, bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "pages", "01.md");
  const md = readFileSync(path, "utf8");
  expect(md).toContain(from);
  writeFileSync(path, md.replace(from, to));
  const said = await runAo(["save", file], {});
  return { out: said.text, md: readFileSync(path, "utf8") };
}

it("lets a footer grow up to the page's number where the page's other lines are short", async () => {
  const bytes = page([
    ...["Flow", "Head", "Power", "Speed"].map((w, i) => at(42, 700 - 14 * i, 9, w)),
    at(42, 30, 7, "Penhale Quay Pumps - data sheet - Issue 2 - March 2026"),
    at(260, 30, 7, "2/4"),
  ]);
  const { out, md } = await reworded("Pump.pdf", bytes, "Issue 2 - March 2026", "Issue 3 - December 2026");
  expect(out).not.toContain("room for about");
  expect(md).toContain("Issue 3 - December 2026");
});

it("holds a line to its own column where another column stands beside it", async () => {
  const left = ["The pump stands on a level", "bed of concrete and is held", "by four bolts of the size", "given in the table below"];
  const right = ["Check the seal each month", "and the oil each quarter", "and keep a record of both", "in the book by the door"];
  const bytes = page([...left.map((t, i) => at(42, 700 - 14 * i, 10, t)), ...right.map((t, i) => at(190, 700 - 14 * i, 10, t))]);
  const { out } = await reworded("Columns.pdf", bytes, "by four bolts of the size", "by four bolts of the size here");
  expect(out).toContain("room for about");
});
