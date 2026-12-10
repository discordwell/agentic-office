// What a PDF keeps of values ao replaced. A revision for each save would keep every replaced field value readable in
// its own revision, so on a file no signature covers, a save that replaces a value writes the file whole.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** One Letter page with one text field under its label. */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 11 Tf 72 712 Td (Job title) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /FT /Tx /T (title) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [72 680 300 700] >>",
  ]);

/** fields.md with the one field's value set to `value`. */
function fill(file: string, value: string): void {
  const path = join(`${file}.ao`, "fields.md");
  const text = readFileSync(path, "utf8").replace(/^(\{\w{6}\} [^\n]*?:)[^\n]*$/mu, `$1 ${value}`);
  writeFileSync(path, text);
}

describe("a field value replaced by a later save", () => {
  it("leaves no earlier value of ours in a file no signature covers, and the receipt says so", async () => {
    const file = written("Form.pdf", form());
    await runAo(["open", file], {});
    fill(file, "Night porter 1111");
    expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
    await runAo(["open", file], {});
    fill(file, "Day porter 2222");
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(/written whole .*no earlier value/u);
    const now = readFileSync(file).toString("latin1");
    expect(now.match(/startxref/gu)?.length).toBe(1);
    expect(now).not.toContain("1111");
    expect(now).toContain("2222");
  });
});
