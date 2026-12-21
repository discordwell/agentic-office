// A one-line box's value that no viewer cuts. Preview lays a field's value out itself at /DA's size in the field's
// box, and PDFium and PDF.js do too where a form sets /NeedAppearances: a date set to wrap in a box 22 pt wide reads
// "04/" in Preview, though the printed cell around it is 120 pt wide. A box narrower than its printed cell is widened
// within it, up to printed text there; a value that fits on one line only under the size floor is drawn and stored at
// the size that fits.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** Each line of a table drawn as a path of its own, as a word processor draws a grid. */
const lines = (rows: readonly number[], cols: readonly number[]): string[] => [
  ...rows.map((y) => `${cols[0]} ${y} m ${cols.at(-1)} ${y} l S`),
  ...cols.map((x) => `${x} ${rows[0]} m ${x} ${rows.at(-1)} l S`),
];

const field = (name: string, label: string, rect: string): string =>
  `<< /FT /Tx /T (${name}) /TU (${label}) /DA (0 g /TiRo 9.5 Tf) /Subtype /Widget /P 3 0 R /F 4 /Rect [${rect}] >>`;

/**
 * A Letter page with a table of two rows of three cells, the middle cell 120 pt wide, each holding a date box 21.85 pt
 * wide at its left; the second row prints a hint in that cell's free room. Below the table, a box 40 by 11 pt alone,
 * too low for a line at the form's size wrapped.
 */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R 8 0 R] /NeedAppearances true /DR << /Font << /TiRo 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 7 0 R 8 0 R] >>",
    stream(
      "",
      [
        "0 0 0 RG 0.5 w",
        ...lines([670, 695, 720], [100, 220, 340, 400]),
        "BT /F1 10 Tf 104 704 Td (Sample date) Tj ET",
        "BT /F1 10 Tf 104 679 Td (Check date) Tj ET",
        "BT /F1 8 Tf 300 679 Td (dd/mm) Tj ET",
        "BT /F1 10 Tf 104 624 Td (Receipt date) Tj ET",
      ].join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>",
    field("Sampled", "Sample date", "224.4 695.2 246.25 719.8"),
    field("Checked", "Check date", "224.4 670.2 246.25 694.8"),
    field("Received", "Receipt date", "180 620 220 631"),
  ]);

/** Each object's body as the file's last revision writes it. */
function objectsOf(file: string): Map<number, string> {
  const out = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    out.set(Number(m[1]), m[2] ?? "");
  return out;
}

const numbers = (body: string, key: string): number[] =>
  (new RegExp(`/${key}\\s*\\[([^\\]]*)\\]`, "u").exec(body)?.[1] ?? "")
    .trim()
    .split(/\s+/u)
    .map(Number);
const sizeOf = (body: string): number => Number(/([\d.]+)\s+Tf/u.exec(body)?.[1]);
const wraps = (body: string): boolean => (Number(/\/Ff\s+(\d+)/u.exec(body)?.[1] ?? 0) & 4096) > 0;

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

describe("a date in a one-line box too narrow for it", () => {
  it("is shown whole in every viewer: its box widened within its printed cell, or one line under the floor", async () => {
    const file = written("Dates.pdf", form());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const text = readFileSync(fieldsPath(file), "utf8");
    const filled = text
      .split("\n")
      .map((l) => (l.startsWith("{") && l.includes(" date") ? `${l} 04/08/2026` : l));
    writeFileSync(fieldsPath(file), filled.join("\n"));
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).not.toContain("Left to fix");

    const objects = objectsOf(file);
    const [sampled, checked, received] = [6, 7, 8].map((n) => objects.get(n) ?? "");
    // Widened in its cell, at the form's size, on one line: wider than the date's 43.3 pt at 9.5 pt and its padding.
    const wide = numbers(sampled ?? "", "Rect");
    expect((wide[2] ?? 0) - (wide[0] ?? 0)).toBeGreaterThan(43.3 + 4);
    expect((wide[2] ?? 0) <= 340 && (wide[0] ?? 0) >= 220).toBe(true);
    expect([wide[1], wide[3]]).toEqual([695.2, 719.8]);
    expect(sizeOf(sampled ?? "")).toBe(9.5);
    expect(wraps(sampled ?? "")).toBe(false);
    const line = said.text.split("\n").find((l) => l.includes("Sample date")) ?? "";
    expect(line).toMatch(/widened/u);
    expect(line).toMatch(/in every viewer/u);
    // The cell's room holds a printed hint at x 300: the box grows up to it and no further, in its own row.
    const near = numbers(checked ?? "", "Rect");
    expect([near[0], near[1], near[3]]).toEqual([224.4, 670.2, 694.8]);
    expect((near[2] ?? 0) > 247 && (near[2] ?? 0) < 300).toBe(true);
    // One line, under 70% of the form's 9.5 pt and no less than 4 pt, stored where viewers read it.
    expect(sizeOf(received ?? "")).toBeLessThan(9.5 * 0.7);
    expect(sizeOf(received ?? "")).toBeGreaterThanOrEqual(4);
    expect(wraps(received ?? "")).toBe(false);
    expect(said.text.split("\n").find((l) => l.includes("Receipt date"))).toMatch(
      /drawn at [\d.]+ pt to fit/u,
    );
  });

  it("says once, with their count, that boxes grew within their printed cells", async () => {
    const file = written("Dates.pdf", form());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const text = readFileSync(fieldsPath(file), "utf8");
    const filled = text
      .split("\n")
      .map((l) => (l.startsWith("{") && /(Sample|Check) date/u.test(l) ? `${l} 04/08/2026` : l));
    writeFileSync(fieldsPath(file), filled.join("\n"));
    const said = await runAo(["save", file], {});
    const lines = said.text.split("\n");
    const line = (label: string): string => lines.find((l) => l.includes(label)) ?? "";
    expect({
      exit: said.exit,
      told: lines.filter((l) => l.includes("a change to the form itself")),
      sample: /its box widened from 21\.8 to [\d.]+ pt wide, so it shows in every viewer$/u.test(
        line("Sample date"),
      ),
      check: /its box widened from 21\.8 to [\d.]+ pt wide, so it shows in every viewer$/u.test(
        line("Check date"),
      ),
    }).toEqual({
      exit: 0,
      told: [
        "2 boxes grown within the printed cells they sit in, as their lines say, a change to the form itself: say so in your reply",
      ],
      sample: true,
      check: true,
    });
  });
});
