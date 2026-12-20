// A filled value shows whole in every viewer, at the largest size its printed cell allows. Preview lays a several-line
// field's value out itself from the box's top, at /DA's size rounded to a whole point, its first line on a whole-point
// baseline under the top, and clips it 3.1 pt above the box's bottom (measured with macOS 26.5's PDFKit); PDFium and
// PDF.js lay it out too where the form sets /NeedAppearances. A value Preview would cut is named in the receipt. A value past ASCII is stored as UTF-16, since one stored as
// PDFDocEncoding reads as no value in qpdf's JSON.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const box = (x0: number, y0: number, x1: number, y1: number): string =>
  `${x0} ${y0} m ${x1} ${y0} l ${x1} ${y1} l ${x0} ${y1} l h S`;

const field = (name: string, label: string, rect: string, da: string, ff: number): string =>
  `<< /FT /Tx /T (${name}) /TU (${label}) /Ff ${ff} /DA (${da}) /Subtype /Widget /P 3 0 R /F 4 /Rect [${rect}] >>`;

/**
 * A Letter page that sets /NeedAppearances: a 500 by 23 pt cell with a 7 pt label at its top over a several-line box
 * 54.85 by 12.9 pt; a row of a table, a 10.5 pt label in one cell and a several-line box 13.7 by 14.1 pt in the next
 * cell, 65 by 20 pt; a like box with no cell drawn round it beside its 10.5 pt label; a one-line box; a choice
 * box 74.9 by 12.9 pt in a 165 pt cell; and a several-line box 54.85 by 9 pt beside its label, too low for any line.
 */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R 8 0 R 9 0 R 10 0 R 11 0 R 12 0 R] /NeedAppearances true /DR << /Font << /TiRo 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> >> /Annots [7 0 R 8 0 R 9 0 R 10 0 R 11 0 R 12 0 R] >>",
    stream(
      "",
      [
        "0 0 0 RG 0.5 w",
        box(50, 700, 550, 723),
        "BT /F1 7 Tf 54 716 Td (Full name) Tj ET",
        box(100, 580, 140, 600),
        box(140, 580, 205, 600),
        "BT /F1 10.5 Tf 104 586 Td (Mark 1) Tj ET",
        "BT /F1 10.5 Tf 104 546 Td (Mark 2) Tj ET",
        "BT /F1 10 Tf 250 544 Td (Floor) Tj ET",
        box(50, 640, 215, 663),
        "BT /F1 7 Tf 54 656 Td (Studies) Tj ET",
        "BT /F1 7 Tf 260 644 Td (Surname) Tj ET",
      ].join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    field("Name", "Full name", "54.35 701.3 109.2 714.2", "0.5 g /TiRo 9.5 Tf", 4096),
    field("MarkOne", "Mark 1", "144.35 582.9 158.05 597", "0.5 g /TiRo 10.5 Tf", 4096),
    field("MarkTwo", "Mark 2", "144.35 542.9 158.05 557", "0.5 g /TiRo 10.5 Tf", 4096),
    field("Floor", "Floor", "300 540 380 555", "0 g /TiRo 10 Tf", 0),
    "<< /FT /Ch /T (Studies) /TU (Studies) /Ff 131072 /Opt [(None) (Licenciatura, master o equivalente)] /DA (0 g /TiRo 9.5 Tf) /Subtype /Widget /P 3 0 R /F 4 /Rect [54.35 641.3 129.25 654.2] >>",
    field("Surname", "Surname", "300 640 354.85 649", "0.5 g /TiRo 9.5 Tf", 4096),
  ]);

/** Each object's body as the file's last revision writes it. */
function objectsOf(file: string): Map<number, string> {
  const out = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    out.set(Number(m[1]), m[2] ?? "");
  return out;
}

const rectOf = (body: string): number[] =>
  (/\/Rect\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "").trim().split(/\s+/u).map(Number);
const sizeOf = (body: string): number => Number(/([\d.]+)\s+Tf/u.exec(body)?.[1]);
const flagsOf = (body: string): number => Number(/\/Ff\s+(\d+)/u.exec(body)?.[1] ?? 0);

/** The first baseline under a several-line box's top at each whole size Preview draws. */
const FIRST: Readonly<Record<number, number>> = {
  6: 9,
  7: 9,
  8: 11,
  9: 12,
  10: 13,
  11: 13,
  12: 14,
};

/** Whether Preview shows one line of capitals or digits at `size` whole in a several-line box `height` points tall. */
const previewWhole = (height: number, size: number): boolean =>
  (FIRST[Math.round(size)] ?? Infinity) + 0.02 * Math.round(size) + 3.1 <= height + 1e-6;

/** /V's bytes, from a literal or a hex string. */
function valueBytes(body: string): number[] {
  const hex = /\/V\s*<([0-9A-Fa-f\s]*)>/u.exec(body)?.[1];
  if (hex !== undefined)
    return (hex.replace(/\s/gu, "").match(/../gu) ?? []).map((h) => Number.parseInt(h, 16));
  const lit = /\/V\s*\(((?:\\.|[^\\)])*)\)/u.exec(body)?.[1] ?? "";
  return Array.from(
    lit.replace(/\\([0-7]{1,3})/gu, (_, o: string) => String.fromCharCode(Number.parseInt(o, 8))),
    (c) => c.charCodeAt(0),
  );
}

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

async function filled(values: Record<string, string>): Promise<{ file: string; said: string }> {
  const file = written("Form.pdf", form());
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

const lineOf = (said: string, words: string): string =>
  said.split("\n").find((l) => l.includes(words)) ?? "";

describe("a filled value in a box smaller than its printed cell", () => {
  it("shows whole in every viewer: a several-line box one line tall is widened in its cell, at a size Preview shows whole", async () => {
    const { file, said } = await filled({ "Full name": "ROBERT JAMES DOYLE" });
    expect(said).not.toContain("Left to fix");
    expect(lineOf(said, "Full name")).toMatch(/widened/u);
    expect(lineOf(said, "Full name")).toMatch(/in every viewer/u);
    const name = objectsOf(file).get(7) ?? "";
    const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = rectOf(name);
    expect(x1 - x0).toBeGreaterThan(54.85 + 1);
    expect(x0 >= 50 && x1 <= 550 && y0 >= 700 && y1 <= 723).toBe(true);
    expect(flagsOf(name) & 4096).toBe(4096);
    expect(sizeOf(name)).toBeGreaterThanOrEqual(9.5 * 0.7 - 1e-6);
    expect(previewWhole(y1 - y0, sizeOf(name))).toBe(true);
  });

  it("is drawn at the largest size its cell allows, and a smaller one is named beside the text printed level with it", async () => {
    const { file, said } = await filled({ "Mark 1": "37", "Mark 2": "36" });
    const one = objectsOf(file).get(8) ?? "";
    const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = rectOf(one);
    // Grown within its cell, at the form's size or a tenth under it, which Preview shows whole there.
    expect(x0 >= 140 && x1 <= 205 && y0 >= 580 && y1 <= 600).toBe(true);
    expect(y1 - y0).toBeGreaterThan(14.1);
    expect(sizeOf(one)).toBeGreaterThanOrEqual(10.4);
    expect(previewWhole(y1 - y0, sizeOf(one))).toBe(true);
    expect(lineOf(said, "Mark 1")).not.toMatch(/printed beside it/u);
    // No cell to grow in: drawn small, and the receipt says it is under the 10.5 pt label beside it, and why.
    const two = lineOf(said, "Mark 2");
    expect(sizeOf(objectsOf(file).get(9) ?? "")).toBeLessThan(10.5 - 1);
    expect(two).toMatch(/under the 10\.5 pt text printed beside it: its box, 13\.7 by 14\.1 pt/u);
  });

  it("as a choice, is widened in its cell and shows whole beside the arrow viewers draw at the box's end", async () => {
    const { file, said } = await filled({ Studies: "Licenciatura, master o equivalente" });
    expect(said).not.toContain("Left to fix");
    expect(lineOf(said, "Studies")).toMatch(/widened.*in every viewer/u);
    const [x0 = 0, , x1 = 0] = rectOf(objectsOf(file).get(11) ?? "");
    expect(x0 >= 50 && x1 <= 215 && x1 - x0 > 120).toBe(true);
  });

  it("in a several-line box too low for a line Preview shows whole, with no cell to grow in, is named as cut", async () => {
    const { said } = await filled({ Surname: "DOYLE" });
    expect(lineOf(said, "Surname")).toMatch(/Preview.*cut/u);
    expect(said).toContain("Left to fix");
  });

  it("past ASCII, is stored as UTF-16, which every reader reads as text", async () => {
    const { file } = await filled({ Floor: "3º" });
    const bytes = valueBytes(objectsOf(file).get(10) ?? "");
    const utf16 = bytes[0] === 0xfe && bytes[1] === 0xff;
    expect(utf16 || bytes.every((b) => b < 0x7f)).toBe(true);
    expect(bytes.length).toBeGreaterThan(0);
  });
});
