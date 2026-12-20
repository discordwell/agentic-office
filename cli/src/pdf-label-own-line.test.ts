// A short label printed on a box's own line, just left of it, names the box, though an instruction paragraph is set
// right above that line at the same left edge: the paragraph ends its sentence on the line above, so the label's line
// starts a label of its own. fields.md and the save's receipt then name the field by the same words. A checkbox's
// label before it is read the same way.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LABEL = "Hay left after the sales (C minus S)";
const TICK = "Tick if the bales are kept dry";
/**
 * Two instructions of two lines, each sentence ended on the second, then LABEL on the text box's line and TICK on the
 * checkbox's, at 9 pt from x 52.
 */
const LINES = [
  "Take the bales you sold (S) from the bales you cut (C) this summer. If",
  "nothing is left, write a nought in the box.",
  LABEL,
  "Keep the bales off the floor of the barn and away from its walls. If",
  "the roof leaks, move them up to the loft.",
  TICK,
];
const esc = (s: string): string => s.replace(/[()\\]/gu, "\\$&");

/**
 * An A4 page of LINES 11 points apart, the second instruction 25 points below the first label, each box starting a
 * little after its label ends, its label its tooltip.
 */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R] /NeedAppearances true /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 7 0 R] >>",
    stream(
      "",
      [
        ...LINES.map((l, i) => `BT /F1 9 Tf 52 ${748 - 11 * i - (i < 3 ? 0 : 25)} Td (${esc(l)}) Tj ET`),
        "0.3 G 0.6 w 210 719 120 16 re S 170 665 10 10 re S",
      ].join("\n"),
    ),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Type /Ann#6Ft /Sub#74ype /Widget /FT /Tx /F 4 /P 3 0 R /T (hay_left) /TU (${esc(LABEL)}) /R#65ct [210 719 330 735] /DA (/Helv 9 Tf 0 g) >>`,
    `<< /Type /Ann#6Ft /Sub#74ype /Widget /FT /Btn /F 4 /P 3 0 R /T (kept_dry) /TU (${TICK}) /R#65ct [170 665 180 675] /V /Off /AS /Off >>`,
  ]);

it("names a box by the label on its own line, not by the paragraph above, in fields.md and the receipt", async () => {
  const file = written("Fodder.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const named = lines.filter((l) => /^\{\w{6}\} /u.test(l)).map((l) => l.replace(/^\{\w{6}\} /u, ""));
  expect(named).toEqual([`${LABEL}:`, `${TICK}: unchecked`]);
  const at = lines.findIndex((l) => /^\{\w{6}\} /u.test(l));
  lines[at] = `${lines[at]} 12`;
  writeFileSync(path, lines.join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  expect(saved.text).toContain(`fields.md line ${at + 1} ${LABEL}: "" → "12"`);
});
