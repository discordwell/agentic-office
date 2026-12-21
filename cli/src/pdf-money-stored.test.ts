// A money field (AFNumber_Format, 2 decimals, "$") shows a value its own way and stores it as a plain number. The
// save's receipt shows the value as the form shows it, and says what the file stores only where that is not what was
// typed, quoting what was typed only where the form shows it otherwise.
// A key such as /R#65ct holds one letter as # and its hex code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LABEL = "marrows sold at the gate";
const FORMAT = '\\(2, 0, 0, 0, "$", true\\);';

/** A Letter page with LABEL printed left of a money field. */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 6 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> >> /Annots [5 0 R] >>",
    stream("", `BT /F1 10 Tf 72 706 Td (${LABEL}) Tj ET`),
    `<< /FT /Tx /T (marrows) /TU (${LABEL}) /DA (/Helv 10 Tf 0 g) /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [220 700 330 720] /MK << /BC [0 0 0] >> /AA << /F << /S /JavaScript /JS (AFNumber_Format${FORMAT}) >> /K << /S /JavaScript /JS (AFNumber_Keystroke${FORMAT}) >> >> >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

/** The receipt's line for the field, after `typed` is written in it and saved. */
async function receiptLine(typed: string): Promise<string> {
  const file = written("Gate.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "fields.md");
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/\[\$ with 2 decimals\]:\n/u);
  writeFileSync(path, text.replace(/(\[\$ with 2 decimals\]:)\n/u, (_, head: string) => `${head} ${typed}\n`));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  return saved.text.split("\n").find((l) => l.includes(`${LABEL}:`)) ?? "";
}

it("says what the file stores where it is not what was typed, though the form shows what was typed", async () => {
  expect(await receiptLine("$1,234.50")).toMatch(/: "" → "\$1,234\.50"; stored as "1234\.50"$/u);
});

it("quotes what was typed where the form shows it otherwise", async () => {
  expect(await receiptLine("1,234.5")).toMatch(
    /: "" → "\$1,234\.50"; stored as "1234\.50", from "1,234\.5"$/u,
  );
});

it("says nothing more where the file stores what was typed", async () => {
  expect(await receiptLine("1234.50")).toMatch(/: "" → "\$1,234\.50"$/u);
});
