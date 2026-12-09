// A several-line value is stored at a size Preview shows every line of. Preview (PDFKit) lays /V out itself at /DA's
// size rounded half up to a whole point, and draws a second line only in a box at least 32 pt tall at 11 pt, 30 pt at
// 10 pt (macOS PDFKit, Helvetica, 2026-12-09). The box is a building permit's Description of work: 504 by 30 pt, a
// border, Helvetica at the automatic size. Preview drew 11.4 pt there as "…a new 20-amp" and cut "circuit.", and
// showed the whole value on one line at 10 pt.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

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

/** The widget's /DA size as the file's last revision writes it. */
function daSize(file: string): number {
  const bodies = [...readFileSync(file, "latin1").matchAll(/\b6 0 obj\b([\s\S]*?)endobj/gu)];
  const da = /\/DA\s*\(([^)]*)\)/u.exec(bodies.at(-1)?.[1] ?? "")?.[1] ?? "";
  return Number(/([\d.]+)\s+Tf/u.exec(da)?.[1]);
}

describe("a several-line value at the automatic size", () => {
  it("is stored at a size Preview draws every line of, and the receipt says that size", async () => {
    const file = written("Permit.pdf", form());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const fields = join(`${file}.ao`, "fields.md");
    const lines = readFileSync(fields, "utf8").split("\n");
    writeFileSync(
      fields,
      lines
        .map((l) => (l.startsWith("{") && l.includes("} Description") ? `${l} ${VALUE}` : l))
        .join("\n"),
    );
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    const size = daSize(file);
    // At 11 pt the value takes two lines, which need a box 32 pt tall; at 10 pt it is one line.
    expect(Math.floor(size + 0.5)).toBe(10);
    const line = said.text.split("\n").find((l) => l.includes("Description")) ?? "";
    expect(line).toContain(`drawn at ${size} pt`);
    expect(line).not.toMatch(/cut/u);
  });
});
