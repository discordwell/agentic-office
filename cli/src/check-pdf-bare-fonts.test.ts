// ao check on the ticks and answers of a PDF's form whose drawings call a font that neither they nor their page list: a
// form that has its viewers draw its fields anew may hold such drawings, and a script that turns that off shows them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

interface Form {
  readonly ticked?: boolean;
  readonly answer?: string;
  /** Whether it asks for its fields to be drawn anew. */
  readonly anew?: boolean;
  /** The fonts that the drawings list, and that the page does. */
  readonly own?: string;
  readonly page?: string;
}
const BOTH = "/F 5 0 R /ZaDb 6 0 R";
const fonts = (list: string): string => (list === "" ? "" : `/Resources << /Font << ${list} >> >>`);

/** A page with a tick box and a field of words, whose drawings are set in the form's own two fonts. */
function berth({ ticked = false, answer = "", anew = false, own = "", page = "/G 5 0 R" }: Form): string {
  const [state, look] = [ticked ? "Yes" : "Off", `/Type /XObject /Sub#74ype /Form /BBox [0 0 140 14] ${fonts(own)}`];
  return written(
    "Berth.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R 10 0 R] ${anew ? "/NeedAppearances true " : ""}/DR << /Font << ${BOTH} >> >> >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R ${fonts(page)} /Annots [7 0 R 10 0 R] >>`,
      stream("", words(72, 100, "Shore power").replaceAll("/F ", "/G ")),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /ZapfDingbats >>",
      `<< /Type /An#6eot /Sub#74ype /Widget /P 3 0 R /FT /Btn /T (power) /TU (Shore power) /V /${state} /AS /${state} /Re#63t [160 686 174 700] /F 4 /DA (/ZaDb 0 Tf 0 g) /AP << /N << /Yes 8 0 R /Off 9 0 R >> >> >>`,
      stream(look, "q 0 g BT /ZaDb 12 Tf 2 3 Td (4) Tj ET Q"),
      stream(look, ""),
      `<< /Type /An#6eot /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (boat) /TU (Boat) /V (${answer}) /Re#63t [160 640 300 654] /F 4 /DA (/F 10 Tf 0 g) /AP << /N 11 0 R >> >>`,
      stream(look, answer === "" ? "" : `/Tx BMC BT /F 10 Tf 2 3 Td (${answer}) Tj ET EMC`),
    ]),
  );
}

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const POPPLER = "viewers built on Poppler, such as Evince and Okular";
const TICK = `- the form: the tick in "Shore power" shows as "4" in Chrome and not at all in ${POPPLER}: its drawing sets it in /ZaDb, which neither the drawing nor its page lists as a font.`;
const GIVE = "give each drawing (/AP) that font in its own /Resources, under /Font.";

it("names the ticks of a form that a script took from being drawn anew, and the way back", async () => {
  expect(await findings(berth({ ticked: true }), berth({ anew: true }))).toEqual([`${TICK} Set /NeedAppearances (/AcroForm) back to true, as the form had it, or ${GIVE}`]);
  expect(await findings(berth({ ticked: true }), berth({}))).toEqual([`${TICK} ${GIVE.replace("give", "Give")}`]);
});

it("names an answer in words, which some viewers leave out", async () => {
  expect(await findings(berth({ answer: "Heron" }), berth({}))).toEqual([
    `- the form: the answer in "Boat" does not show in ${POPPLER}: its drawing sets it in /F, which neither the drawing nor its page lists as a font. ${GIVE.replace("give", "Give")}`,
  ]);
});

it("says nothing where the drawing or its page lists the font, or the form is drawn anew, or nothing is set", async () => {
  const filled = { ticked: true, answer: "Heron" };
  for (const form of [{ ...filled, own: BOTH }, { ...filled, page: `/G 5 0 R ${BOTH}` }, { ...filled, anew: true }, {}]) expect(await findings(berth(form), berth({ anew: true }))).toEqual([]);
  // What showed so before is no news.
  expect(await findings(berth(filled), berth(filled))).toEqual([]);
});
