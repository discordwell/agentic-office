// ao check on a PDF whose script set a drawing right into a page or a box, where a stream has to be an object of its
// own: PDFium shows such a page blank, which was called an empty page to take out.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const FORM = "/Type /XObject /Sub#74ype /Form /BBox [0 0 200 30]";
const drawing = stream(FORM, "1 0 0 rg 0 0 200 30 re f");

/** A page of one line with a note on it, whose words, picture and note's look are each written as given. */
const page = ({ contents = "4 0 R", picture = "7 0 R", look = "7 0 R" }): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] /Contents ${contents} /Resources << /Font << /F1 5 0 R >> /XObject << /X1 ${picture} >> >> /Annots [6 0 R] >>`,
    stream("", "BT /F1 14 Tf 40 240 Td (Nets dried on the east wall) Tj ET q 1 0 0 1 40 50 cm /X1 Do Q"),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Sub#74ype /Stamp /P 3 0 R /F 4 /Re#63t [40 100 240 130] /Contents (Mind the step) /AP << /N ${look} >> >>`,
    drawing,
  ]);

async function findings(now: Uint8Array, old: Uint8Array | null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Net loft, as it was.pdf", old)];
  const { text } = await runAo(["check", written("Net loft.pdf", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it.each([
  ["a page's contents", { contents: stream("", "BT /F1 14 Tf 40 240 Td (Nets dried on the east wall) Tj ET") }, "page 1 holds a drawing written inside the page's own object (/Contents)", 'page[NameObject("/Contents")]'],
  ["a picture of a page", { picture: drawing }, "page 1 holds a drawing written inside the page's own object (/Resources /XObject /X1)", 'page["/Resources"]["/XObject"][NameObject("/X1")]'],
  ["the look of a note", { look: drawing }, `"Mind the step" holds a drawing written inside the box's own object (/AP /N)`, 'annot["/AP"][NameObject("/N")]'],
])("names %s written inside another object, alone, and how to make it one of its own", async (_, inside, seen, way) => {
  const said = [expect.stringMatching(/^- the file: /u)];
  for (const old of [page({}), null]) {
    const lines = await findings(page(inside), old);
    expect(lines).toEqual(said);
    expect(lines[0]).toContain(seen);
    expect(lines[0]).toContain(`(pypdf: ${way} = writer._add_object(drawing))`);
  }
  expect(await findings(page(inside), page(inside))).not.toContainEqual(expect.stringContaining("written inside"));
});

it("says nothing of drawings that are objects of their own", async () => {
  expect(await findings(page({}), page({}))).toEqual([]);
});
