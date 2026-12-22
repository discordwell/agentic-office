// What a page depends on outside its own dictionary comes with it when pages move, go or join another file: the crop
// box and font its page tree gives it, and the fonts of its form; and what the file says of its pages follows them: a
// named place and the page it opens on where that page stays, and neither those nor its page labels where they no
// longer hold.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { unmarkedPicture } from "./testing/unmarked-picture.ts";

afterEach(removeFolders);

/** Two pages that hold only their content: the page tree gives them their size, crop box and font. */
const skein = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R >>",
  "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 612 792] /CropBox [60 500 360 760] /Resources << /Font << /F1 7 0 R >> >> >>",
  "<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>",
  "<< /Type /Page /Parent 2 0 R /Contents 6 0 R >>",
  stream("", "BT /F1 24 Tf 72 700 Td (Skein one) Tj ET"),
  stream("", "BT /F1 24 Tf 72 600 Td (Skein two) Tj ET"),
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Oblique >>",
]);

/** The page as ao draws it, by PDFium. */
const drawn = (file: string, page: number): string =>
  unmarkedPicture(join(`${file}.pages`, `page-0${String(page)}.png`));

/** page-order.md's page lines as `change` leaves them, saved. */
async function ordered(file: string, change: (lines: string[]) => string[]): Promise<string> {
  const lines = folderLines(file, "page-order.md").filter((l) => l.startsWith("{"));
  writeFileSync(join(`${file}.ao`, "page-order.md"), `${change(lines).join("\n")}\n`);
  return (await runAo(["save", file], {})).text;
}

it("draws a page whose crop box and font its page tree gives as before, moved or brought into another file", async () => {
  const f = besides({ "skein.pdf": skein, "betony.pdf": textPdf([{ lines: ["Betony list"] }]) });
  const [own = "", other = ""] = Object.values(f);
  await runAo(["open", own], {});
  await runAo(["open", other], {});
  const [one, two] = [drawn(own, 1), drawn(own, 2)];
  expect(await ordered(other, (lines) => ['page 2 of "skein.pdf"', ...lines])).toContain("betony.pdf: 2 pages.");
  expect(await ordered(own, (lines) => lines.reverse())).toContain("Saved the pages of skein.pdf");
  expect([one === two, drawn(own, 1) === two, drawn(own, 2) === one, drawn(other, 1) === two]).toEqual([
    false,
    true,
    true,
    true,
  ]);
});

const field = (name: string, font: string): string =>
  `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${name}) /DA (/${font} 11 Tf 0 g) /Rect [72 600 300 622] /P 3 0 R /F 4 >>`;
/** One page with one text field, set in a font of the form's own (object 7). */
const form = (name: string, font: string, base: string): Uint8Array =>
  textPdf(
    [{ lines: [`${name} form`], keys: " /Annots [6 0 R]" }],
    ` /AcroForm << /Fields [6 0 R] /DR << /Font << /${font} 7 0 R >> >> >>`,
    [field(name, font), `<< /Type /Font /Subtype /Type1 /BaseFont /${base} >>`],
  );

it("writes a value into a joined form's field in that form's own font", async () => {
  const f = besides({ "betony.pdf": form("Betony", "Helv", "Helvetica"), "skein.pdf": form("Skein", "HeOb", "Helvetica-Oblique") });
  const [a = "", b = ""] = Object.values(f);
  const made = join(dirname(a), "forms.pdf");
  await runAo(["new", made, "--from", a, b], {});
  const path = join(`${made}.ao`, "fields.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(/^(\{[^}]*\} Skein.*)$/mu, "$1 In stock"));
  expect((await runAo(["save", made], {})).text).toMatch(/Skein: "" → "In stock"/u);
  const text = readFileSync(made, "latin1");
  const font = /\/HeOb (\d+) 0 R/u.exec(text)?.[1] ?? "none";
  expect(new RegExp(`(?:^|\\s)${font} 0 obj\\s*<<[^>]*>>`, "u").exec(text)?.[0]).toContain("/BaseFont /Helvetica-Oblique");
  expect(text).toMatch(/\/HeOb 11 Tf[\s\S]{0,80}\(In stock\)/u);
});

/** Three pages, labelled i to iii, with a named place on each of the last two; the file opens on its second. */
const chantry = textPdf(
  ["one", "two", "three"].map((n) => ({ lines: [`Chantry ${n}`] })),
  " /Dests << /Second [4 0 R /Fit] /Third [5 0 R /Fit] >> /OpenAction [4 0 R /Fit] /PageLabels << /Nums [0 << /S /r >>] >>",
);

/** The catalog of a file ao wrote, on one line, from the plain text it writes its objects in. */
const catalogOf = (file: string): string =>
  (/obj\s*(<<\s*\/Type \/Catalog(?:(?!endobj)[\s\S])*)/u.exec(readFileSync(file, "latin1"))?.[1] ?? "").replace(/\s+/gu, " ");

it("keeps a named place and the page the file opens on with that page, and drops them and the page labels without it", async () => {
  const f = besides({ "chantry.pdf": chantry })["chantry.pdf"] ?? "";
  await runAo(["open", f], {});
  await ordered(f, ([one = "", two = "", three = ""]) => [two, three, one]);
  expect(catalogOf(f)).toMatch(/\/OpenAction \[ 4 0 R \/Fit \]/u);
  expect(catalogOf(f)).toMatch(/\/Second \[ 4 0 R \/Fit \] \/Third \[ 5 0 R \/Fit \]/u);
  expect(catalogOf(f)).not.toContain("/PageLabels");
  await ordered(f, ([, three = "", one = ""]) => [three, one]);
  expect(catalogOf(f)).toMatch(/\/Third \[ 5 0 R \/Fit \]/u);
  expect(catalogOf(f)).not.toMatch(/\/OpenAction|\/Second/u);
});
