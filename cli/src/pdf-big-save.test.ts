// A PDF's save of hundreds of lines goes in one, whatever their number.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const range = (n: number): number[] => Array.from({ length: n }, (_, k) => k);

/** A form of `count` one-line fields, thirty a page, each after its printed name. */
function form(count: number): string {
  const pages = Math.ceil(count / 30);
  const [page, field] = [(p: number): number => 5 + 2 * p, (f: number): number => 5 + 2 * pages + f];
  const on = (p: number): number[] => range(count).filter((f) => Math.floor(f / 30) === p);
  const y = (f: number): number => 740 - 23 * (f % 30);
  return written(
    "berth book.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /AcroForm 4 0 R >>",
      `<< /Type /Pages /Kids [${range(pages).map((p) => `${page(p)} 0 R`).join(" ")}] /Count ${pages} >>`,
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      `<< /Fields [${range(count).map((f) => `${field(f)} 0 R`).join(" ")}] /DR << /Font << /F1 3 0 R >> >> /DA (/F1 10 Tf 0 g) >>`,
      ...range(pages).flatMap((p) => [
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${page(p) + 1} 0 R /Resources << /Font << /F1 3 0 R >> >> /Annots [${on(p).map((f) => `${field(f)} 0 R`).join(" ")}] >>`,
        stream("", on(p).map((f) => `BT /F1 10 Tf 72 ${y(f) + 4} Td (Berth ${f + 1}:) Tj ET`).join("\n")),
      ]),
      ...range(count).map(
        (f) =>
          `<< /Type /Annot /Subtype /Widget /FT /Tx /T (berth${f + 1}) /V () /DA (/F1 10 Tf 0 g) /F 4 /P ${page(Math.floor(f / 30))} 0 R /Rect [150 ${y(f)} 400 ${y(f) + 16}] >>`,
      ),
    ]),
  );
}

it("fills more than five hundred fields in one save", { timeout: 300_000 }, async () => {
  const file = form(540);
  expect((await ao("open", file)).exit).toBe(0);
  const fields = join(`${file}.ao`, "fields.md");
  writeFileSync(fields, readFileSync(fields, "utf8").replace(/^(\{\w+\} Berth (\d+):).*$/gmu, "$1 The lugger Tern $2"));
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/^Saved berth book\.pdf: 540 fields, /mu);
  expect(saved.exit).toBe(0);
  expect(readFileSync(fields, "utf8")).toMatch(/^\{\w+\} Berth 540: The lugger Tern 540$/mu);
});
