// A note saved after a value that was replaced: that value's save wrote the file whole, so the file no longer starts
// with the bytes it came in with, and the receipt of the note does not say it does.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LONG = "Mattock with its two spare handles, the long string line and all of the small pegs";

/** A slip of one line at 8 pt that holds a value of its own. */
const slip = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DR << /Font << /Helv 5 0 R >> >> >> >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
  stream("", "BT /F1 14 Tf 40 250 Td (What the store lends) Tj ET\nBT /F1 9 Tf 40 213 Td (Tool lent) Tj ET"),
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  "<< /Type /Annot /Subtype /Widget /P 3 0 R /F 4 /Rect [120 206 280 222] /FT /Tx /T (tool) /V (Dibber) /DA (/Helv 8 Tf 0 g) >>",
]);

const text = (file: string): string => readFileSync(file, "latin1");

it("says of a note saved after a file was written whole that the bytes before it are unchanged, no more", async () => {
  const file = written("Slip.pdf", slip);
  const save = async (): Promise<string> => {
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    return said.text.split("\n")[0] ?? "";
  };
  await runAo(["open", file], {});
  const fields = join(`${file}.ao`, "fields.md");
  writeFileSync(fields, readFileSync(fields, "utf8").replace("Tool lent: Dibber", `Tool lent: ${LONG}`));
  expect(await save()).toContain("with the file written whole");
  const whole = text(file);

  appendFileSync(join(`${file}.ao`, "notes.md"), 'on page 1 "store lends": Seen at the counter.\n');
  const said = await save();
  const before = whole.slice(0, whole.indexOf("%ao update"));
  expect(before.length).toBeGreaterThan(0);
  expect({
    asItCame: text(file).startsWith(Buffer.from(slip).toString("latin1")),
    same: text(file).startsWith(before),
  }).toEqual({ asItCame: false, same: true });
  expect(said).not.toContain("as it came in");
  expect(said).toContain("in one revision that takes in your earlier saves' own, with the bytes before it unchanged");
});
