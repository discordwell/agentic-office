// ao check on a PDF's page whose words were taken off: a crest that stood on it before is no picture of them, and a
// picture drawn since is.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const CREST = "q 60 0 0 60 276 700 cm /Im Do Q";
const PAGE_WIDE = "q 612 0 0 792 0 0 cm /Im Do Q";
const WORDS = "BT /F 12 Tf 72 600 Td (The boats go in on the first of May.) Tj ET";
const leaflet = (name: string, ...drawn: readonly string[]): string =>
  written(
    name,
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> /XObject << /Im 6 0 R >> >> >>",
      stream("", drawn.join("\n")),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica >>",
      stream("/Type /XObject /Sub#74ype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x"),
    ]),
  );
const said = async (...drawn: readonly string[]): Promise<string> => (await runAo(["check", leaflet("Leaflet, new.pdf", ...drawn), "--against", leaflet("Leaflet.pdf", CREST, WORDS)], { PATH: "" })).text;
const pictured = async (...drawn: readonly string[]): Promise<boolean> => (await said(...drawn)).includes("its words are a picture now");

it("calls a picture drawn since the words went a picture of them, and none that stood there", async () => {
  expect(await pictured(CREST, PAGE_WIDE)).toBe(true);
  expect(await pictured(CREST)).toBe(false);
});

it("leaves a page as a picture where that was asked for", async () => {
  expect(await said(CREST, PAGE_WIDE)).toContain("Write the page's words as text, not as a drawing of them, unless a picture was asked for, as to keep them from being copied.");
});
