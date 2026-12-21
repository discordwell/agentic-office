// A value typed after the label's colon typed twice, `Date of loan:: 4 May 1971`, is stored without that colon; a
// colon the value itself starts with, set after a space, is kept.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lastBody, pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const card = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 9 Tf 40 213 Td (Date of loan:) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Annot /Subtype /Widget /FT /Tx /T (day) /Rect [120 206 280 222] /DA (/Helv 9 Tf 0 g) /F 4 /P 3 0 R >>",
  ]);

it.each([
  [":: 4 May 1971", "4 May 1971"],
  [": : 4 May 1971", ": 4 May 1971"],
  [": 4 May 1971", "4 May 1971"],
])("stores a line ending `%s` as `%s`", async (typed, stored) => {
  const file = written("Toolcard.pdf", card());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "fields.md");
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^\{\w+\} Date of loan:$/mu);
  writeFileSync(path, text.replace(/^(\{\w+\} Date of loan):$/mu, `$1${typed}`));
  const said = await runAo(["save", file], {});
  expect(said.exit, said.text).toBe(0);
  expect(/\/V\s*\(([^)]*)\)/u.exec(lastBody(readFileSync(file), 6))?.[1]).toBe(stored);
});
