// ao check on what a PDF has as a whole and a new file its pages are copied into has not: the list that keeps a layer
// switched off, and the mark of a file for an archive.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const held = (name: string, words: string, y: number): string => `/OC /${name} BDC BT /F1 12 Tf 72 ${y} Td (${words}) Tj ET EMC`;
const LAYERS = ["<< /Type /OCG /Name (Times) >>", "<< /Type /OCG /Name (Office only) >>"];
const listing = (config: string): string => ` /OCProperties << /OCGs [6 0 R 7 0 R] /D << ${config} >> >>`;
/** A page on the ferry's times, with a layer that all may see and one that is for the office. */
const ferry = (catalog: string, last = "The pier shuts at six."): Uint8Array =>
  textPdf([{ lines: ["Ferry times", last], draw: [held("On", "Boats leave at ten.", 600), held("Off", "Ask the office for a discount.", 560)].join("\n"), resources: " /Properties << /On 6 0 R /Off 7 0 R >>" }], catalog, LAYERS);
const OFF = ferry(listing("/OFF [7 0 R]"));

async function found(now: Uint8Array, was: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Ferry.pdf", now), "--against", written("Ferry, as it was.pdf", was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const ITSELF = "hange and save the old file itself (pypdf: `PdfWriter(clone_from=old_name)`; PyMuPDF: `pymupdf.open(old_name)`), not a new one its pages are copied into";

it("names a layer that was switched off and shows now, as the file lists no layers any more", async () => {
  expect(await found(ferry(""), OFF)).toEqual([
    `- page 1: what stands on the layer "Office only" shows now ("Ask the office for a discount."): it was switched off, and the file's list of layers, which said so, is gone. Copy the pages with \`ao new <file> --from <old files>\`, which keeps such a layer off, or c${ITSELF}.`,
  ]);
});

it("says nothing where the layer is still off, was on before, was switched on in the file's list, or went from the page", async () => {
  expect(await found(ferry(listing("/OFF [7 0 R]"), "The pier shuts at six o'clock."), OFF)).toEqual([]);
  expect(await found(ferry(""), ferry(listing("")))).toEqual([]);
  expect(await found(ferry(listing("")), OFF)).toEqual([]);
  expect(await found(textPdf([{ lines: ["Ferry times", "The pier shuts at six."], draw: held("On", "Boats leave at ten.", 600), resources: " /Properties << /On 6 0 R >>" }], "", LAYERS), OFF)).toEqual([]);
});

it("names the mark of a file for an archive that is gone, and not from a file of some of its pages", async () => {
  const xmp = '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" pdfaid:part="2" pdfaid:conformance="B"/></rdf:RDF></x:xmpmeta>';
  const [first, second] = [{ lines: ["Ferry times", "Boats leave at ten."] }, { lines: ["Fares", "Adults pay four crowns."] }];
  const marked = textPdf([first, second], " /Meta#64ata 8 0 R", [stream("/Type /Meta#64ata /Sub#74ype /XML", xmp)]);
  expect(await found(textPdf([first, second]), marked)).toEqual([
    `- the file: it was marked as PDF/A-2b, the kind that archives, courts and offices ask for, and is no longer. C${ITSELF}, or say in your reply that it is an ordinary PDF now.`,
  ]);
  expect(await found(textPdf([first]), marked)).toEqual([]);
});

it("says that a typeface's name written again in another encoding shows other letters, and not that they are printed over the old ones", async () => {
  const fares = (name: string): Uint8Array =>
    textPdf([{ lines: ["Ferry times"], draw: "q /Fm1 Do Q", resources: " /XObject << /Fm1 6 0 R >>" }], "", [
      stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 612 792] /Resources << /Font << /G 7 0 R >> >>", "BT /G 14 Tf 72 600 Td <B4ACC6B1BCDBB8F1> Tj ET"),
      `<< /Type /Font /Sub#74ype /TrueType /BaseFont /${name} /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 32 /Widths [500] /FontDescriptor 8 0 R >>`,
      `<< /Type /FontDescriptor /FontName /${name} /Flags 32 /FontBBox [0 -141 996 859] /ItalicAngle 0 /Ascent 859 /Descent -141 /CapHeight 683 /StemV 80 >>`,
    ]);
  const [older, utf8] = [fares("#BA#DA#CC#E5"), fares("#E9#BB#91#E4#BD#93")];
  expect(await found(utf8, older)).toEqual([
    expect.stringMatching(/^- page 1: words show as other letters in Chrome, "[^"]+" for "船票价格": their typeface is not in the file, only its name, and that name was written again in another encoding, as pypdf does on every save\. Make the change with PyMuPDF/u),
  ]);
  expect(await found(older, older)).toEqual([]);
});
