// A value written again in a box an earlier save drew smaller is drawn at the size its box and the form's other values
// give it, not at the size the earlier value needed: a door's corrected value reads as large as the floor's beside it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const DA = "0.5 0.5 0.5 rg /TiRo 9.5 Tf";
/** Two boxes of one kind, 12.9 pt high, that wrap, in Times at 9.5 pt in grey, as a word processor exports them. */
const boxes = (): Uint8Array =>
  pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R] /NeedAppearances true /DR << /Font << /TiRo 5 0 R >> >> >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 8 0 R >> >> /Annots [6 0 R 7 0 R] >>",
    stream("", "BT /F1 9 Tf 52 700 Td (Piso) Tj ET\nBT /F1 9 Tf 122 700 Td (Puerta) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>",
    `<< /FT /Tx /T (piso) /Ff 4096 /DA (${DA}) /Subtype /Widget /P 3 0 R /Rect [52.8 680 107.7 692.9] >>`,
    `<< /FT /Tx /T (puerta) /Ff 4096 /DA (${DA}) /Subtype /Widget /P 3 0 R /Rect [122.8 680 177.7 692.9] >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

function fill(file: string, values: Readonly<Record<string, string>>): void {
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8")
    .split("\n")
    .map((l) => {
      const key = Object.keys(values).find((k) => l.startsWith("{") && l.toLowerCase().includes(k));
      return key === undefined ? l : `${l.slice(0, l.lastIndexOf(":") + 1)} ${values[key] ?? ""}`;
    });
  writeFileSync(path, lines.join("\n"));
}

/** The size the saved file's /DA of field `n` sets, as its last definition holds it. */
function daSize(file: string, n: number): number {
  const bodies = [...readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu)];
  const body = bodies.filter((m) => Number(m[1]) === n).at(-1)?.[2] ?? "";
  return Number(/\/DA\s*\([^)]*?([\d.]+)\s+Tf/u.exec(body)?.[1] ?? "0");
}

it("draws a value written again at the size of its kind's other values, not the size the last one needed", async () => {
  const file = written("Padron.pdf", boxes());
  await runAo(["open", file], {});
  fill(file, { piso: "CALLE", puerta: "IZQUIERDA" });
  expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
  await runAo(["open", file], {});
  fill(file, { puerta: "DERECHA" });
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).not.toMatch(/not written/iu);
  expect(daSize(file, 6)).toBeGreaterThan(0);
  expect(daSize(file, 7)).toBe(daSize(file, 6));
});
