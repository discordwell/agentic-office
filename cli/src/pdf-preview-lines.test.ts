// A several-line value is stored at a size Preview shows every line of in the box's font, and a later save names one
// an earlier save sized so Preview cuts it. Preview (PDFKit) lays /V out itself at /DA's size rounded half up to a whole
// point, and draws a second line only in a box at least 32 pt tall at 11 pt, 30 pt at 10 pt (macOS PDFKit, Helvetica,
// 2026-12-09). The permit's box is a building permit's Description of work: 504 by 30 pt, a border, Helvetica at the
// automatic size. Preview drew 11.4 pt there as "…a new 20-amp" and cut "circuit.", and showed the whole value on one
// line at 10 pt.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const DONE = "nothing more needs checking";

const VALUE =
  "Convert the detached garage into a home office, with insulation, two new windows and a new 20-amp circuit.";

const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 9 Tf 54 608 Td (Description of work) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Annot /Subtype /Widget /FT /Tx /T (Description) /TU (Description of work) /Ff 4096 /DA (/Helv 0 Tf 0 g) /MK << /BC [0] /BG [1] >> /P 3 0 R /F 4 /Rect [54 574.2 558 604.2] /AP << /N 7 0 R >> >>",
    stream(
      "/Type /XObject /Subtype /Form /BBox [0 0 504 30] /Resources << /Font << /Helv 5 0 R >> >>",
      "/Tx BMC\nEMC",
    ),
  ]);

/** Object `num`'s /DA size as the file's last revision writes it. */
function daSize(file: string, num = 6): number {
  const object = new RegExp(`\\b${num} 0 obj\\b([\\s\\S]*?)endobj`, "gu");
  const bodies = [...readFileSync(file, "latin1").matchAll(object)];
  const da = /\/DA\s*\(([^)]*)\)/u.exec(bodies.at(-1)?.[1] ?? "")?.[1] ?? "";
  return Number(/([\d.]+)\s+Tf/u.exec(da)?.[1]);
}

/** Writes `values` as the values of the fields.md lines that hold their keys, then saves. */
async function saved(file: string, values: Readonly<Record<string, string>>): Promise<string> {
  const fields = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(fields, "utf8")
    .split("\n")
    .map((l) => {
      const key = Object.keys(values).find((k) => l.startsWith("{") && l.includes(`} ${k}`));
      return key === undefined ? l : `${l.slice(0, l.lastIndexOf(":") + 1)} ${values[key]}`;
    });
  writeFileSync(fields, lines.join("\n"));
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  return said.text;
}

const opened = async (name: string, bytes: Uint8Array): Promise<string> => {
  const file = written(name, bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
};

describe("a several-line value at the automatic size", () => {
  it("is stored at a size Preview draws every line of, and the receipt says that size", async () => {
    const file = await opened("Permit.pdf", form());
    const said = await saved(file, { Description: VALUE });
    const size = daSize(file);
    // At 11 pt the value takes two lines, which need a box 32 pt tall; at 10 pt it is one line.
    expect(Math.floor(size + 0.5)).toBe(10);
    const line = said.split("\n").find((l) => l.includes("Description")) ?? "";
    expect(line).toContain(`drawn at ${size} pt`);
    expect(line).not.toMatch(/cut/u);
  });
});

// Three lines in 300 by 42 pt boxes at a fixed 10 pt: Preview shows them whole in Helvetica, which needs 42 pt, and cuts
// the third in Times, which needs 45 pt at 10 and 39 at 9; two 10 pt Helvetica lines with descenders need 30 pt, as
// without (macOS PDFKit, 2026-12-09).
const fonts = (): Uint8Array => {
  const box = (name: string, font: string, y: number, h: number): string =>
    `<< /Type /Annot /Subtype /Widget /FT /Tx /Ff 4096 /T (${name}) /TU (${name}) /Rect [54 ${y} 354 ${y + h}] /F 4 /P 3 0 R /DA (/${font} 10 Tf 0 g) /MK << /BG [1] >> /BS << /W 0 >> >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R 5 0 R 6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 7 0 R /TiRo 8 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Annots [4 0 R 5 0 R 6 0 R] >>",
    box("Times box", "TiRo", 600, 42),
    box("Helvetica box", "Helv", 500, 42),
    box("Descender box", "Helv", 400, 30),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>",
  ]);
};
const THREE = "Line 1 of the value\\nLine 2 of the value\\nLine 3 of the value";

describe("several lines at a fixed size, by the box's font", () => {
  it("are stored at the largest size Preview shows whole in that font, and kept where it shows them", async () => {
    const file = await opened("Boxes.pdf", fonts());
    const said = await saved(file, {
      "Times box": THREE,
      "Helvetica box": THREE,
      "Descender box": "Line 1 of the value\\ngypsy jumping quietly",
    });
    // Preview draws a stored size rounded half up: the Times box at 9, the largest whole size 42 pt holds there.
    expect(Math.floor(daSize(file, 4) + 0.5)).toBe(9);
    expect(daSize(file, 5)).toBe(10);
    expect(daSize(file, 6)).toBe(10);
    expect(said).toContain(`drawn at ${daSize(file, 4)} pt to fit`);
  });
});

/** `base` and one update of ours after it, as an earlier save of ao wrote it: object `num` written again as `body`. */
function ourUpdate(base: Uint8Array, num: number, body: string): Uint8Array {
  const head = Array.from(base, (b) => String.fromCharCode(b)).join("");
  const prev = /startxref\s+(\d+)/u.exec(head)?.[1] ?? "";
  const size = /\/Size (\d+)/u.exec(head)?.[1] ?? "";
  const mark = "%ao update\n";
  const object = `${num} 0 obj\n${body}\nendobj\n`;
  const at = head.length + mark.length;
  const xref = `xref\n0 1\n0000000000 65535 f\r\n${num} 1\n${String(at).padStart(10, "0")} 00000 n\r\n`;
  const trailer = `trailer\n<< /Size ${size} /Root 1 0 R /Prev ${prev} >>\nstartxref\n${at + object.length}\n%%EOF\n`;
  return Uint8Array.from(head + mark + object + xref + trailer, (c) => c.charCodeAt(0) & 0xff);
}

/**
 * The permit as ao 0.1.5 saved it: Description of work stored at 11.4 pt by an update of ours, where Preview sets the
 * value on two lines and draws the first alone (the owner's PDFKit drawing of that save), and an empty Owner email.
 */
function savedByAo015(): Uint8Array {
  const description = (rest: string): string =>
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (Description) /TU (Description of work) /Ff 4096 ${rest} /MK << /BC [0] /BG [1] >> /P 3 0 R /F 4 /Rect [54 574.2 558 604.2] >>`;
  const form = pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 7 0 R] >>",
    stream(
      "",
      "BT /F1 9 Tf 54 608 Td (Description of work) Tj ET\nBT /F1 9 Tf 54 678 Td (Owner email) Tj ET",
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    description("/DA (/Helv 0 Tf 0 g)"),
    "<< /Type /Annot /Subtype /Widget /FT /Tx /T (OwnerEmail) /TU (Owner email) /DA (/Helv 0 Tf 0 g) /MK << /BC [0] /BG [1] >> /P 3 0 R /F 4 /Rect [54 660 300 674] >>",
  ]);
  return ourUpdate(form, 6, description(`/DA (/Helv 11.4 Tf 0 g) /V (${VALUE})`));
}

describe("a several-line value an earlier save sized so Preview cuts it", () => {
  it("is left to fix after a save of another field, until two saves write it again", async () => {
    const file = await opened("Permit.pdf", savedByAo015());
    const other = await saved(file, { "Owner email": "pat.owner@example.com" });
    expect(other.trimEnd().split("\n").at(-1)).toMatch(
      /^Left to fix in Preview, from an earlier save: fields\.md line \d+ Description of work \(Preview draws it at 11 pt/u,
    );
    expect(other).not.toContain(DONE);
    // The fix it names: empty the value and save, then write it back and save.
    await saved(file, { Description: "" });
    const again = await saved(file, { Description: VALUE });
    expect(Math.floor(daSize(file) + 0.5)).toBe(10);
    expect(again).not.toContain("Left to fix");
    expect(again).toContain(DONE);
  });
});
