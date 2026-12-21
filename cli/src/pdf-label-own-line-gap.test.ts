// A checkbox's label printed on the box's own line, ending 2 em before the box, names the box, though an instruction
// paragraph whose sentence ends on the line above touches the box from above.
// A key such as /R#65ct holds one letter as # and its hex code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** At 9 pt Helvetica from x 52 it ends at x 173. */
const LABEL = "Ewes brought down to the fold";
const LINES = [
  "Count the ewes on the hill (H) and the ewes moved to the lower field (M). If",
  "none were moved, leave the second box blank.",
  LABEL,
];
const esc = (s: string): string => s.replace(/[()\\]/gu, "\\$&");

/** An A4 page of LINES at 9 pt, 11.25 and 11 points apart, and a checkbox 18 points (2 em) after LABEL. */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /NeedAppearances true >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream(
      "",
      [
        ...LINES.map((l, i) => `BT /F1 9 Tf 52 ${[747.64, 736.39, 725.39][i]} Td (${esc(l)}) Tj ET`),
        "0.3 G 0.6 w 191 722 10 10 re S",
      ].join("\n"),
    ),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /FT /Btn /T (brought_down) /TU (${LABEL}) /V /Off /AS /Off /Sub#74ype /Widget /F 4 /P 3 0 R /R#65ct [191 722 201 732] >>`,
  ]);

it("names a checkbox by its label 2 em before it on its line, not by the paragraph above", async () => {
  const file = written("Ewes.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const named = readFileSync(join(`${file}.ao`, "fields.md"), "utf8")
    .split("\n")
    .filter((l) => /^\{\w{6}\} /u.test(l))
    .map((l) => l.replace(/^\{\w{6}\} /u, ""));
  expect(named).toEqual([`${LABEL}: unchecked`]);
});
