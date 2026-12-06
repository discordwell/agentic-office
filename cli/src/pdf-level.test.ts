// A printed note beside a row of a table sits level with that row: no taller than its text needs where the page has
// room on the row, clear of the page's edge, and its receipt names the row it is level with, after a change of its
// text too.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const NAMES = [
  "Lamps",
  "Doors",
  "Paint",
  "Locks",
  "Glass",
  "Gutters",
  "Fences",
  "Signs",
  "Drains",
  "Steps",
];
/** Each row's baseline, 12 pt apart, as a printed table's rows are. */
const baseline = (i: number): number => 700 - 12 * i;

/** A Letter page with a table of ten rows: a code 50 pt from the left edge, a name and an amount. */
const table = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream(
      "",
      NAMES.map(
        (name, i) =>
          `BT /F1 9 Tf 50 ${baseline(i)} Td (B${201 + i}) Tj 100 0 Td (${name}) Tj 220 0 Td (${(i + 3) * 1111}) Tj ET`,
      ).join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

/** The /Rect and text size of each free-text note the file's last revision writes. */
function boxesOf(file: string): { readonly box: number[]; readonly size: number }[] {
  const out = new Map<number, { box: number[]; size: number }>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu)) {
    const body = m[2] ?? "";
    if (!/\/Subtype\s*\/FreeText/u.test(body)) continue;
    const r = /\/Rect\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "";
    const size = Number(/([\d.]+)\s+Tf/u.exec(body)?.[1]);
    out.set(Number(m[1]), { box: r.trim().split(/\s+/u).map(Number), size });
  }
  return [...out.values()];
}

/**
 * The rows a box reaches over by more than a point, by index: a row's capitals and figures rise about 6.5 pt from its
 * baseline at 9 pt.
 */
const rowsInside = (box: readonly number[]): number[] =>
  NAMES.flatMap((_, i) => {
    const over = Math.min(box[3] ?? 0, baseline(i) + 6.5) - Math.max(box[1] ?? 0, baseline(i));
    return over > 1 ? [i] : [];
  });

const notesPath = (file: string): string => join(`${file}.ao`, "notes.md");

describe("a printed note on a row of a table", () => {
  it("sits level with that row alone, clear of the page's edge, and the receipt names the row", async () => {
    const file = written("Rows.pdf", table());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const text = readFileSync(notesPath(file), "utf8");
    const note = "Paid twice: on 4 May and again on 9 May.";
    writeFileSync(notesPath(file), `${text.trimEnd()}\nprinted on page 1 "B203": ${note}\n`);
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);

    const [{ box, size } = { box: [], size: 0 }] = boxesOf(file);
    expect(rowsInside(box)).toEqual([2]);
    // One line of text, as the page's right margin holds it: no taller than a line and its padding, in whole points.
    expect((box[3] ?? 0) - (box[1] ?? 0)).toBeLessThanOrEqual(Math.ceil(size * 1.2 + 8));
    expect(
      Math.min(box[0] ?? 0, box[1] ?? 0, 612 - (box[2] ?? 0), 792 - (box[3] ?? 0)),
    ).toBeGreaterThanOrEqual(12);
    const line = said.text.split("\n").find((l) => l.includes('"B203"')) ?? "";
    expect(line).toMatch(/level with "B203 Paint/u);

    // A change of its text places its box again, and says where.
    const saved = readFileSync(notesPath(file), "utf8");
    writeFileSync(notesPath(file), saved.replace(note, "Paid twice."));
    const changed = await runAo(["save", file], {});
    expect(changed.text.split("\n").find((l) => l.includes("printed note changed"))).toMatch(
      /level with "B203 Paint/u,
    );
    const [again = { box: [], size: 0 }] = boxesOf(file);
    expect(rowsInside(again.box)).toEqual([2]);
  });
});
