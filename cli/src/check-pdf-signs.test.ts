// ao check on ticks a PDF sets in a sign font under the encoding of a font of letters, which viewers built on Poppler
// leave out: named in a field's look and on the page itself, and not where the font keeps its own codes.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

interface Signs {
  /** The /Encoding of ZapfDingbats, as the file writes it. */
  readonly encoding?: string;
  readonly print?: string;
  readonly ticked?: boolean;
  readonly redrawn?: boolean;
}
const WIN = "/WinAnsiEncoding";

/** A page with a tick box of a form, and what it prints beside it in the sign font G. */
function berth({ encoding = "", print = "", ticked = false, redrawn = false }: Signs): string {
  const fonts = "/Resources << /Font << /F 5 0 R /G 6 0 R >> >>";
  return written(
    "Berth.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R]${redrawn ? " /NeedAppearances true" : ""} >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R ${fonts} /Annots [7 0 R] >>`,
      stream("", `${words(72, 100, "Shore power")}\n${print}`),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      `<< /Type /Font /Sub#74ype /Type1 /BaseFont /ZapfDingbats${encoding === "" ? "" : ` /Encoding ${encoding}`} >>`,
      `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /FT /Btn /T (power) /TU (Shore power) /V /${ticked ? "Yes" : "Off"} /AS /${ticked ? "Yes" : "Off"} /Re#63t [160 686 174 700] /F 4 /AP << /N << /Yes 8 0 R /Off 9 0 R >> >> >>`,
      stream(`/Type /XObject /Sub#74ype /Form /BBox [0 0 14 14] ${fonts}`, "BT /G 12 Tf 2 3 Td (4) Tj ET"),
      stream(`/Type /XObject /Sub#74ype /Form /BBox [0 0 14 14] ${fonts}`, ""),
    ]),
  );
}

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const said = (where: string): string =>
  `- the file: the ticks or signs ${where} do not show in viewers built on Poppler, such as Evince and Okular: their font, /ZapfDingbats, is given the encoding of a font of letters. Once they are set, take /Encoding out of the dictionary of that font.`;
const TICK = "BT /G 12 Tf 200 689 Td (4) Tj ET";

it("names a tick in a box, and one printed on the page, whose font has the encoding of letters", async () => {
  expect(await findings(berth({ encoding: WIN, ticked: true }), berth({}))).toEqual([said('in the form\'s "Shore power"')]);
  expect(await findings(berth({ encoding: `<< /Type /Encoding /BaseEncoding ${WIN} >>`, print: TICK }))).toEqual([said("on page 1")]);
});

it("says nothing where the font keeps its own codes or names each sign, or no sign is set in it", async () => {
  expect(await findings(berth({ ticked: true, print: TICK }))).toEqual([]);
  expect(await findings(berth({ encoding: `<< /BaseEncoding ${WIN} /Differences [52 /a20] >>`, ticked: true }))).toEqual([]);
  expect(await findings(berth({ encoding: WIN }))).toEqual([]);
});

it("says nothing of a tick that such a viewer draws anew, or that stood so before", async () => {
  expect(await findings(berth({ encoding: WIN, ticked: true, redrawn: true }))).toEqual([]);
  expect(await findings(berth({ encoding: WIN, ticked: true, print: TICK }), berth({ encoding: WIN, ticked: true, print: TICK }))).toEqual([]);
});
