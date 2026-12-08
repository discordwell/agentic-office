// A value in a box too low for its line at the form's size shows whole in Preview and in PDFium. Preview (PDFKit)
// draws a text field from /V and /DA, never /AP, with or without /NeedAppearances, at /DA's size rounded to a whole
// point, and at 12 pt for a several-line automatic size. A several-line field's first line sits on a whole-point
// baseline under the box's top and is clipped 3.1 pt above the box's bottom; a one-line field or a comb is centred and
// shrunk to the box. PDFium draws /AP: the value shows whole when every run's glyphs lie inside the stream's clip.
// Measured with macOS 26.5's PDFKit page drawing in Helvetica and Times: each value's ink against the same value in a
// box tall enough, at 0.05 pt steps of the box's height.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const MULTILINE = 4096;
const COMB = 16777216;

const field = (name: string, rect: string, da: string, ff: number, more = ""): string =>
  `<< /FT /Tx /T (${name}) /TU (${name}) /Ff ${ff} /DA (${da}) ${more} /Subtype /Widget /P 3 0 R /F 4 /Rect [${rect}] >>`;

/** Each field: its name, its /Rect, its /DA, its flags, and any other keys. */
const FIELDS: readonly (readonly [string, string, string, number, string?])[] = [
  ["Born", "300 700 354.85 712.9", "0.5 g /TiRo 9.5 Tf", MULTILINE],
  ["Arrived", "300 670 354.85 681.5", "0.5 g /TiRo 9.5 Tf", MULTILINE],
  ["Notes", "300 640 400 650.8", "0 g /Helv 0 Tf", MULTILINE],
  ["Names", "300 540 420 557", "0 g /Helv 10 Tf", MULTILINE],
  ["Code", "300 610 420 619", "0 g /Helv 12 Tf", 0],
  ["Zip", "300 580 500 590", "0 g /Helv 12 Tf", COMB, "/MaxLen 10"],
];

/**
 * A Letter page that sets /NeedAppearances, as LibreOffice writes its forms: each field's name printed to its left,
 * and no lines drawn, so no box has a printed cell to grow in.
 */
const form = (): Uint8Array => {
  const refs = FIELDS.map((_, i) => `${7 + i} 0 R`).join(" ");
  const labels = FIELDS.map(([name, rect]) => {
    const [, y0 = 0] = rect.split(" ").map(Number);
    return `BT /F1 9 Tf 120 ${y0 + 2} Td (${name}) Tj ET`;
  });
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /NeedAppearances true /DR << /Font << /Helv 5 0 R /TiRo 6 0 R >> >> >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [${refs}] >>`,
    stream("", labels.join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>",
    ...FIELDS.map(([name, rect, da, ff, more]) => field(name, rect, da, ff, more)),
  ]);
};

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
const daSize = (body: string): number =>
  Number(/\/DA\s*\(([^)]*)\)/u.exec(body)?.[1]?.match(/([\d.]+)\s+Tf/u)?.[1]);
const flags = (body: string): number => Number(/\/Ff\s+(\d+)/u.exec(body)?.[1] ?? 0);

/** The first baseline under a several-line box's top at each whole size Preview draws (the measurement above). */
const FIRST: Readonly<Record<number, number>> = { 4: 7, 5: 8, 6: 9, 7: 9, 8: 11, 9: 12, 10: 13 };

/**
 * Whether Preview shows one line of a several-line field whole: its baseline at the size rounded, and its ink `below`
 * it (an em fraction: 0.02 for digits' round feet, 0.22 for g and y), stay 3.1 pt above the box's bottom.
 */
function previewWhole(height: number, size: number, below: number): boolean {
  const s = Math.round(size);
  return (FIRST[s] ?? Infinity) + below * s + 3.1 <= height + 1e-6;
}

/** Helvetica's and Times's ascender and descender in thousandths, from their AFM files. */
const EXTENT: Readonly<Record<string, readonly [number, number]>> = {
  Helv: [718, -207],
  TiRo: [683, -217],
};

/** Whether every run the widget's /AP draws lies inside the stream's clip, as PDFium draws it. */
function pdfiumWhole(objects: Map<number, string>, widget: string): boolean {
  const n = /\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(widget)?.[1];
  const ap = objects.get(Number(n)) ?? "";
  const clip = /([\d.-]+) ([\d.-]+) ([\d.-]+) ([\d.-]+) re W n/u.exec(ap);
  const font = /\/(\w+) ([\d.]+) Tf/u.exec(ap);
  const [up, down] = EXTENT[font?.[1] ?? ""] ?? [NaN, NaN];
  const size = Number(font?.[2]);
  const bottom = Number(clip?.[2]);
  const top = bottom + Number(clip?.[4]);
  const runs = [...ap.matchAll(/1 0 0 1 [\d.-]+ ([\d.-]+) Tm/gu)].map((m) => Number(m[1]));
  return (
    runs.length > 0 &&
    runs.every(
      (y) => y + (up * size) / 1000 <= top + 0.05 && y + (down * size) / 1000 >= bottom - 0.05,
    )
  );
}

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

async function filled(values: Record<string, string>): Promise<{ file: string; said: string }> {
  const file = written("Low.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const lines = readFileSync(fieldsPath(file), "utf8").split("\n");
  const edited = lines.map((l) => {
    const key = Object.keys(values).find((k) => l.startsWith("{") && l.includes(`} ${k}`));
    return key === undefined ? l : `${l} ${values[key] ?? ""}`;
  });
  writeFileSync(fieldsPath(file), edited.join("\n"));
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  return { file, said: said.text };
}

/** The field's widget body and its height, by its place in FIELDS. */
function widgetOf(objects: Map<number, string>, name: string): { body: string; height: number } {
  const body = objects.get(7 + FIELDS.findIndex(([n]) => n === name)) ?? "";
  const [, y0 = 0, , y1 = 0] = numbers(body, "Rect");
  return { body, height: y1 - y0 };
}

describe("a value in a box too low for its line at the form's size", () => {
  it("in a several-line box one line tall shows whole in Preview and PDFium, smaller where it must be", async () => {
    const { file, said } = await filled({
      Born: "09/04/1952",
      Arrived: "14/01/2027",
      Notes: "09/04/1952",
      Names: "Joy Pegg",
    });
    expect(said).not.toContain("Left to fix");
    const objects = objectsOf(file);
    for (const [name, below] of [
      ["Born", 0.02],
      ["Arrived", 0.02],
      ["Notes", 0.02],
      ["Names", 0.22],
    ] as const) {
      const { body, height } = widgetOf(objects, name);
      expect(flags(body) & MULTILINE, name).toBe(MULTILINE);
      expect(previewWhole(height, daSize(body), below), `${name} in Preview`).toBe(true);
      expect(pdfiumWhole(objects, body), `${name} in PDFium`).toBe(true);
    }
    // Preview would cut a line at the form's 9.5 pt in a box 11.5 pt tall at any size down to 70% of it.
    expect(daSize(widgetOf(objects, "Arrived").body)).toBeLessThan(9.5 * 0.7);
    expect(said.split("\n").find((l) => l.includes("Arrived"))).toMatch(
      /drawn at [\d.]+ pt to fit/u,
    );
  });

  it("in a one-line box or a comb shorter than its font is drawn and stored at a size its box holds", async () => {
    const { file, said } = await filled({ Code: "09/04/1952", Zip: "0123456789" });
    expect(said).not.toContain("Left to fix");
    const objects = objectsOf(file);
    for (const name of ["Code", "Zip"]) {
      const { body } = widgetOf(objects, name);
      // Preview centres a one-line value or a comb's and shrinks it to the box.
      expect(flags(body) & MULTILINE, name).toBe(0);
      expect(pdfiumWhole(objects, body), `${name} in PDFium`).toBe(true);
      expect(daSize(body), name).toBeLessThan(12);
    }
    expect(flags(widgetOf(objects, "Zip").body) & COMB).toBe(COMB);
  });
});
