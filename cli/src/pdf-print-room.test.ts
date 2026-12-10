// A printed note keeps a quarter inch from the page's edge, where a printer with a wide unprinted margin still prints
// it, and 6 pt from the page's own text and drawings, so it reads apart from them: a stamp at a page's foot sits above
// the page's footer, not pressed under or onto it. Where no place keeps both, the receipt names how near the box is
// and the nearest place that keeps both.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

type Box = readonly [number, number, number, number];
const EDGE = 18;
const CLEAR = 6;

const HELVETICA =
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
const page = (w: number, h: number, content: string): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${w} ${h}] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>`,
    stream("", content),
    HELVETICA,
  ]);

/** A Letter page with a running head at its top, a few lines of body, and a form's code at its foot on the right. */
const FOOTED = page(
  612,
  792,
  [
    "BT /F1 10 Tf 72 768 Td (Northfield Supply Company) Tj ET",
    ...[700, 686, 672].map(
      (y) => `BT /F1 11 Tf 72 ${y} Td (I acknowledge that I have received the handbook.) Tj ET`,
    ),
    "BT /F1 9.5 Tf 448 30 Td (Form HR-114 \\(rev. 01/2022\\)) Tj ET",
  ].join("\n"),
);
/**
 * The form code's glyphs in user space: Helvetica's widths of its characters sum to 12559 thousandths of its size;
 * "(" reaches 207 below the baseline and "/" 737 above (Helvetica's metrics).
 */
const FOOTER: Box = [448, 30 - 0.207 * 9.5, 448 + 12.559 * 9.5, 30 + 0.737 * 9.5];

/** A page with room for a box only in a strip at its top and, far below, in a band between two shaded areas. */
const SHADED = page(
  300,
  600,
  [
    "0.9 g 0 220 300 180 re f 0 400 300 174 re f 0 0 300 150 re f",
    "0 g BT /F1 10 Tf 20 560 Td (Annual review) Tj ET",
  ].join("\n"),
);

function addNotes(file: string, lines: readonly string[]): void {
  const path = join(`${file}.ao`, "notes.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
}

/** Each printed note of the saved file, by its text, with its /Rect, as the last definition of its object holds it. */
function printedNotes(file: string): Map<string, Box> {
  const objects = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  const out = new Map<string, Box>();
  for (const body of objects.values()) {
    if (!/\/Subtype\s*\/FreeText\b/u.test(body)) continue;
    const r = (/\/Rect\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "").trim().split(/\s+/u).map(Number);
    out.set(/\/Contents\s*\(([^)]*)\)/u.exec(body)?.[1] ?? "", [
      r[0] ?? 0,
      r[1] ?? 0,
      r[2] ?? 0,
      r[3] ?? 0,
    ]);
  }
  return out;
}

/** The distance between two boxes, 0 when they touch. */
const gap = (a: Box, b: Box): number =>
  Math.hypot(Math.max(0, b[0] - a[2], a[0] - b[2]), Math.max(0, b[1] - a[3], a[1] - b[3]));
const fromEdge = (r: Box, w: number, h: number): number => Math.min(r[0], r[1], w - r[2], h - r[3]);

it("sets a printed note a quarter inch from the page's edge and 6 pt clear of the page's footer", async () => {
  const file = written("Production.pdf", FOOTED);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [
    'printed on page 1 "Northfield Supply Company": Produced 2 March 2026',
    "printed on page 1, 100% down: NSC-000101",
  ]);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  const notes = printedNotes(file);
  expect([...notes.keys()].sort()).toEqual(["NSC-000101", "Produced 2 March 2026"]);
  for (const [text, r] of notes)
    expect({ text, edge: fromEdge(r, 612, 792) >= EDGE - 0.01 }).toEqual({ text, edge: true });
  expect(gap(notes.get("NSC-000101") ?? [0, 0, 0, 0], FOOTER)).toBeGreaterThanOrEqual(CLEAR - 0.25);
});

it("names a printed note nearer the edge or the page's drawings than that, and the nearest place clear of both", async () => {
  const file = written("Review.pdf", SHADED);
  await runAo(["open", file], {});
  addNotes(file, ['printed on page 1 "Annual review": Reviewed']);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(
    /its box lies \d+ pt from the page's edge, where a printer can cut it off/u,
  );
  expect(said.text).toMatch(
    /the nearest place that keeps a quarter inch from the edge and 6 pt from the page's text is [\d.]+ in from what it is about/u,
  );
});
