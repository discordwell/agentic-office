// Links a script put on a page without a word on their border: a viewer then draws a black frame round each.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** A page that names two addresses, each under a link with `border` in it. */
const page = (border: string): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [6 0 R 7 0 R] >>",
    stream("", `${words(72, 100, "The yard: yard.example")} ${words(72, 130, "The watch: watch.example")}`),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...["yard", "watch"].map((at, k) => `<< /Type /Annot /Sub#74ype /Link /Re#63t [70 ${688 - 30 * k} 200 ${704 - 30 * k}] ${border} /A << /S /URI /URI (https://${at}.example) >> >>`),
  ]);

it("names the links that draw a frame where the old file's drew none", async () => {
  const said = async (now: string, was: string): Promise<string[]> =>
    (await runAo(["check", written("Yard.pdf", page(now)), "--against", written("Yard, as it was.pdf", page(was))], {})).text.split("\n").filter((l) => l.startsWith("- "));
  expect(await said("", "/BS << /W 0 >>")).toEqual(["- page 1: 2 links draw a frame round their words, where the file had none. Write /Border [0 0 0] in each of these links."]);
  expect(await said("/Border [0 0 0]", "/BS << /W 0 >>")).toEqual([]);
  expect(await said("", "/C [1 0 0]")).toEqual([]);
});
