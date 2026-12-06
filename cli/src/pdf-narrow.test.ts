// A value in a box too narrow for it, as Preview shows it. Preview lays a field's value out itself and cuts a word
// wider than its box by characters within the box's width less 6 pt: a date set to wrap at 7 pt in a 22 pt box shows
// "04/0" over "8/20" there. With no printed cell to widen it into, the box wraps the date at the largest size every
// viewer shows it whole at, under the floor.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** A Letter page with one date field 21.85 by 25.2 points, set in Times at 9.5 pt, as a table's narrow cell holds. */
const narrow = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DR << /Font << /TiRo 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 10 Tf 72 708 Td (Sample date) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>",
    "<< /FT /Tx /T (Sampled) /TU (Sample date) /DA (0 g /TiRo 9.5 Tf) /Subtype /Widget /P 3 0 R /F 4 /Rect [256.3 700 278.15 725.2] >>",
  ]);

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

describe("a value in a box too narrow for Preview to show it whole", () => {
  it("is wrapped at a size every viewer shows it whole at, under the floor, and said so", async () => {
    const file = written("Narrow.pdf", narrow());
    await runAo(["open", file], {});
    const text = readFileSync(fieldsPath(file), "utf8");
    const line = text.split("\n").find((l) => l.includes("Sample date")) ?? "";
    writeFileSync(fieldsPath(file), text.replace(line, `${line} 04/08/2026`));
    const said = await runAo(["save", file], {});
    expect(said.text).not.toContain("Left to fix");
    expect(said.text).not.toContain("cut off");
    const size = Number(
      /now set to wrap: \d+ lines at ([\d.]+) pt in every viewer/u.exec(said.text)?.[1],
    );
    expect(size).toBeLessThan(9.5 * 0.7);
    expect(size).toBeGreaterThanOrEqual(4);
  });
});
