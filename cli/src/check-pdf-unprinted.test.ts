// ao check names the marks put on a PDF's pages that show on the screen and are left out of a print.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** A page with a line of text and a highlight for each of `flags`, what its /F says; null for none. */
const page = (flags: readonly (string | null)[]): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${flags.map((_, k) => `${6 + k} 0 R`).join(" ")}] >>`,
    stream("", words(72, 700, "The long quay is closed until the piles are in.")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...flags.map((f, k) => {
      const [x0, x1] = [72 + k * 60, 122 + k * 60];
      return `<< /Type /An#6eot /Sub#74ype /Highlight /Re#63t [${x0} 696 ${x1} 712] /QuadPoints [${x0} 712 ${x1} 712 ${x0} 696 ${x1} 696] /C [1 0.9 0.2] /T (Ines Ode) /Contents (Until when? ${k})${f === null ? "" : ` /F ${f}`} >>`;
    }),
  ]);
async function said(now: readonly (string | null)[], old: readonly (string | null)[] = []): Promise<string[]> {
  const { text } = await runAo(["check", written("Quay.pdf", page(now)), "--against", written("Quay, as it was.pdf", page(old))], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("print"));
}

it("names new highlights whose flags leave them out of a print, and how to set them", async () => {
  expect(await said([null, "0", "4"])).toEqual([
    '- page 1: 2 new highlights show on the screen and are left out when the page is printed, as their flags do not say to print them. Set /F to 4 on each (pypdf: annotation[NameObject("/F")] = NumberObject(4)), unless they are for the screen alone.',
  ]);
  expect(await said([null])).toEqual([expect.stringContaining("the new highlight shows on the screen and is left out when the page is printed, as its flags do not say to print it. Set /F to 4 on it")]);
});

it("says nothing where they print, or where the file's own marks do not either", async () => {
  expect(await said(["4", "28"])).toEqual([]);
  expect(await said([null, null], [null])).toEqual([]);
});
