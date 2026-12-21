// A checkbox whose widget has no looks for its states (no /AP, so no on-state name: ISO 32000-1 12.7.4.2.3) is ticked
// when fields.md says `checked`: the save gives it a look of its own for /Yes, the name the standard asks for, and one
// for Off, sets /V and /AS to /Yes, and a viewer draws the tick. A key such as /R#65ct holds one letter as # and its hex
// code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { spawnSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lastBody, pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LABEL = "Ganders housed overnight";

/** A Letter page with LABEL printed left of a 12 pt square the page draws, and a box there with no looks. */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] /NeedAppearances true >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> >> /Annots [5 0 R] >>",
    stream(
      "",
      `BT /F1 10 Tf 72 702 Td (${LABEL}) Tj ET\n0.3 G 0.6 w 300 700 12 12 re S`,
    ),
    `<< /FT /Btn /T (housed) /TU (${LABEL}) /V /Off /AS /Off /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [300 700 312 712] >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

const drawn = spawnSync("pdftoppm", ["-v"]).error === undefined;

/** Dark pixels pdftoppm draws inside a 12 pt box whose lower left corner is (x, y) on a 792 pt page, 3 pt in. */
function inkIn(file: string, x: number, y: number): number {
  const out = join(dirname(file), "box");
  const at = ["-x", `${(x + 3) * 2}`, "-y", `${(792 - y - 9) * 2}`, "-W", "12", "-H", "12"];
  const r = spawnSync("pdftoppm", ["-r", "144", ...at, "-gray", "-singlefile", file, out]);
  expect(r.status).toBe(0);
  const pgm = readFileSync(`${out}.pgm`);
  // A binary PGM: "P5", width, height and the largest value, each ended by one white space, then a byte a pixel.
  let ends = 0;
  let i = 0;
  while (ends < 4 && i < pgm.length) if (/\s/u.test(String.fromCharCode(pgm[i++] ?? 0))) ends++;
  return [...pgm.subarray(i)].filter((p) => p < 128).length;
}

it("ticks a box with no looks for its states, as /Yes with a look of its own a viewer draws", async () => {
  const file = written("Coop.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => l.endsWith(`${LABEL}: unchecked`));
  expect(at).toBeGreaterThan(0);
  lines[at] = (lines[at] ?? "").replace(/unchecked$/u, "checked");
  writeFileSync(path, lines.join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain(`fields.md line ${at + 1} ${LABEL}: unchecked → checked`);
  expect(saved.exit).toBe(0);
  const widget = lastBody(readFileSync(file), 5);
  expect(widget).toMatch(/\/V\s*\/Yes/u);
  expect(widget).toMatch(/\/AS\s*\/Yes/u);
  expect(widget).toMatch(/\/N\s*<<[^>]*\/Yes\s+\d+\s+0\s+R[^>]*\/Off\s+\d+\s+0\s+R/u);
  if (drawn) expect(inkIn(file, 300, 700)).toBeGreaterThan(10);
  expect(readFileSync(path, "utf8")).toContain(`${LABEL}: checked`);
});
