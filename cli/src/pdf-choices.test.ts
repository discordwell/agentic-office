// A choice printed as two boxes of one field, each turning on under its own name ("Yes", "No"), through ao's folder:
// fields.md lists it as one of its words, a save writes it as a choice, not a tick, and its read-back holds though
// PDF.js reads "Off" from the box that has no "No" state.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const widget = (x: number, state: string): string =>
  `<< /Type /Annot /Subtype /Widget /Parent 6 0 R /P 3 0 R /Rect [${x} 697 ${x + 10} 707] /AS /Off /AP << /N << /${state} 9 0 R /Off 10 0 R >> >> >>`;
const twoBoxes = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [7 0 R 8 0 R] >>",
    stream(
      "",
      "BT /F1 10 Tf 72 699 Td (Statement attached:) Tj ET BT /F1 10 Tf 214 699 Td (Yes) Tj ET BT /F1 10 Tf 274 699 Td (No) Tj ET",
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    "<< /FT /Btn /T (Attached) /V /Off /Kids [7 0 R 8 0 R] >>",
    widget(200, "Yes"),
    widget(260, "No"),
    stream("/Type /XObject /Subtype /Form /BBox [0 0 10 10]", "0 0 10 10 re f"),
    stream("/Type /XObject /Subtype /Form /BBox [0 0 10 10]", ""),
  ]);

/** fields.md with the choice's line given `value`. */
function choose(fields: string, value: string): void {
  const text = readFileSync(fields, "utf8");
  writeFileSync(fields, text.replace(/^(\{[^}]+\} .*\[one of: Yes \| No\]:).*$/mu, `$1 ${value}`));
}

describe("a choice printed as two boxes of one field", () => {
  it("is written by its words, and the save reads it back", async () => {
    const file = written("Slip.pdf", twoBoxes());
    await runAo(["open", file], {});
    const fields = join(`${file}.ao`, "fields.md");
    expect(readFileSync(fields, "utf8")).toContain("[one of: Yes | No]:");
    choose(fields, "No");
    const no = await runAo(["save", file], {});
    expect(no.exit).toBe(0);
    expect(no.text).toMatch(/^Saved Slip\.pdf: 1 field,/u);
    expect(readFileSync(fields, "utf8")).toMatch(/\[one of: Yes \| No\]: No$/mu);
    choose(fields, "Yes");
    const yes = await runAo(["save", file], {});
    expect(yes.exit).toBe(0);
    expect(readFileSync(fields, "utf8")).toMatch(/\[one of: Yes \| No\]: Yes$/mu);
  });
});
