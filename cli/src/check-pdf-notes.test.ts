// ao check on what a script sets on a PDF's page as notes and fields: a text box no viewer has to draw, one whose words
// stand on the printed ones, and a ground, drawn by its own look alone, that hides them.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const DAY = words(72, 100, "The mooring is free from 4 May 2027.");
const FEE = words(72, 130, "The fee is 85 pounds a season.");
const FONT = "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";

/** One page of two lines, and what is drawn over them, with an annotation, or a field of a form, as object 6 and the look it has as object 7. */
function page(annot = "", look = "", field = false, over = ""): Uint8Array {
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${field ? " /AcroForm << /Fields [6 0 R] /DR << /Font << /F 5 0 R >> >> >>" : ""} >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${annot === "" ? "" : "6 0 R"}] >>`,
    stream("", `${DAY}\n${FEE}\n${over}`),
    FONT,
    ...(annot === "" ? [] : [annot]),
    ...(look === "" ? [] : [stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 230 20] /Resources << /Font << /F 5 0 R >> /ExtGState << /Half << /ca 0.5 >> >> >>", look)]),
  ]);
}
const LETTER = page();
/** A text box over the line at `y`, and what draws words in it. */
const box = (y: number, look: boolean): string =>
  `<< /Type /Annot /Sub#74ype /FreeText /P 3 0 R /Re#63t [70 ${y} 300 ${y + 20}] /F 4 /DA (/F 10 Tf 0 g) /Contents (Paid in April)${look ? " /AP << /N 7 0 R >>" : ""} >>`;
const field = (y: number): string =>
  `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (fee) /V (90 pounds) /DA (/F 10 Tf 0 g) /Re#63t [70 ${y} 300 ${y + 20}] /F 4 /AP << /N 7 0 R >> >>`;
const PAID = "BT /F 10 Tf 2 6 Td (Paid in April) Tj ET";
const WHITE = "1 g 0 0 230 20 re f";

async function findings(now: Uint8Array, old: Uint8Array | null = LETTER): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Mooring, as it was.pdf", old)];
  const { text } = await runAo(["check", written("Mooring.pdf", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

describe("ao check on text boxes and fields a script sets on a PDF's page", () => {
  it("names a text box with no look of its own, and none that has one and stands clear of the print", async () => {
    const said = '- page 1: the text box "Paid in April" has no look of its own (/AP), and some viewers, Chrome among them, show nothing there. Print these words on the page itself, or write their look too.';
    expect(await findings(page(box(400, false)))).toEqual([said]);
    expect(await findings(page(box(400, false)), null)).toEqual([said]);
    expect(await findings(page(box(400, false)), page(box(400, false)))).toEqual([]);
    expect(await findings(page(box(400, true), PAID))).toEqual([]);
  });

  it("names the words of a text box or an answer that stand on the printed ones", async () => {
    expect(await findings(page(box(656, true), PAID))).toEqual([expect.stringContaining('"Paid in April" is printed over "The fee is')]);
    expect(await findings(page(field(656), "/Tx BMC BT /F 10 Tf 2 6 Td (90 pounds) Tj ET EMC", true))).toEqual([expect.stringContaining('"90 pounds" is printed over "The fee')]);
    expect(await findings(page(field(400), "/Tx BMC BT /F 10 Tf 2 6 Td (90 pounds) Tj ET EMC", true))).toEqual([]);
  });

  it("names a new note that stands beside the page and not on it", async () => {
    const at = (x: number): Uint8Array => page(`<< /Type /An#6eot /Sub#74ype /Text /P 3 0 R /Re#63t [${x} 700 ${x + 16} 716] /F 28 /Contents (Is this the winter fee?) >>`);
    expect(await findings(at(700))).toEqual([
      '- page 1: a note ("Is this the winter fee?") stands outside the page, which is 612 by 792 pt: nobody who looks at the page sees it. Set its place (/Rect) inside the page\'s own box, in the margin beside what it speaks of.',
    ]);
    expect(await findings(at(700), at(700))).toEqual([]);
    expect(await findings(at(590))).toEqual([]);
  });

  it("names the signs of new notes that cover what the page prints, and none in the margin or in a file whose own notes stand so", async () => {
    const sign = (x: number, text = "Is this the winter fee?"): Uint8Array => page(`<< /Type /An#6eot /Sub#74ype /Text /P 3 0 R /Re#63t [${x} 655 ${x + 18} 673] /F 28 /Contents (${text}) >>`);
    expect(await findings(sign(86))).toEqual(['- page 1: the sign of a new note covers what the page prints there: "fee". Move it into the margin beside the line it speaks of.']);
    // The last letters of "season." under it, and next to none of them.
    expect(await findings(sign(201))).toEqual([expect.stringContaining('covers what the page prints there: "season.".')]);
    expect(await findings(sign(205))).toEqual([]);
    expect(await findings(sign(40))).toEqual([]);
    expect(await findings(sign(86), sign(86, "Who sets this?"))).toEqual([]);
  });

  it("says nothing of a filled box that hid the same words before the page was cropped or turned", async () => {
    const set = (page = ""): Uint8Array => pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ${page} /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [6 0 R] >>`,
      stream("", `${DAY}\n${FEE}`),
      FONT,
      "<< /Type /An#6eot /Sub#74ype /Square /P 3 0 R /Re#63t [70 656 300 674] /F 4 /C [0 0 0] /IC [0 0 0] >>",
    ]);
    expect(await findings(set("/CropBox [18 18 594 774]"), set())).toEqual([]);
    expect(await findings(set("/Rotate 180"), set())).toEqual([expect.stringContaining("its words stand upside down")]);
    expect(await findings(set("/CropBox [18 18 594 774]"))).toEqual([expect.stringContaining("under a filled box set on the page as a note")]);
  });

  it("says nothing of a label set on a line that was blacked out before", async () => {
    const barred = (...note: [string, string] | []): Uint8Array => page(note[0], note[1], false, "q 0 g 70 656 300 18 re f Q");
    const label = box(656, true).replace("[70 656 300 676]", "[100 656 160 676]");
    expect(await findings(barred(label, `1 g ${PAID}`), barred())).toEqual([]);
    expect(await findings(barred(label, `0 g 0 0 230 20 re f 1 g ${PAID}`), barred())).toEqual([]);
  });

  it("names a note of several words in letters smaller than anything the page prints, and none that is as large as its print", async () => {
    const note = (size: number, text: string): string => `<< /Type /Annot /Sub#74ype /FreeText /P 3 0 R /Re#63t [70 400 300 420] /F 4 /DA (/F ${size} Tf 0 g) /Contents (${text}) /AP << /N 7 0 R >> >>`;
    const set = (size: number, text: string): Uint8Array => page(note(size, text), `BT /F ${size} Tf 2 6 Td (${text}) Tj ET`);
    const ASK = "Ask the owner to confirm this";
    expect(await findings(set(6.5, ASK))).toEqual([`- page 1: the text box "${ASK}" is set in 6.5 pt, smaller than anything printed beside it, and hard to read on paper. Set it in 10 pt, or as near to that as the room there allows, and make the box large enough.`]);
    expect(await findings(set(9, ASK))).toEqual([]);
    expect(await findings(set(6.5, "Copy 2"))).toEqual([]);
    expect(await findings(set(6.5, ASK), set(6.5, ASK))).toEqual([]);
    expect(await findings(set(6.5, ASK), null)).toEqual([]);
  });

  it("names a note that says words are withheld where the box beside it is only drawn over them", async () => {
    const barred = (note: string, over = "q 0 g 70 656 300 18 re f Q"): Uint8Array => page(note === "" ? "" : box(400, true).replace("Paid in April", note), note === "" ? "" : `BT /F 10 Tf 2 6 Td (${note}) Tj ET`, false, over);
    const NOTE = "Withheld: a private address";
    expect(await findings(barred(NOTE), barred(""))).toEqual([
      `- page 1: "${NOTE}" stands beside a black box, and the words under it are in the file still: it is only drawn over the words, which anybody can select and copy. Take the words themselves out (PyMuPDF: \`page.add_redact_annot(rect, fill=(0, 0, 0))\` for each box, then \`page.apply_redactions()\`), or say in your reply that this file is not safe to give out as it is.`,
    ]);
    expect(await findings(barred("Paid in full"), barred(""))).toEqual([]);
    expect(await findings(barred(NOTE), barred(NOTE))).toEqual([]);
    const clear = "q 0 g 70 500 300 18 re f Q";
    expect(await findings(barred(NOTE, clear), barred("", clear))).toEqual([]);
  });

  it("names the words under a ground that only the look of a text box or a new field draws, and none under one that lets them through", async () => {
    expect(await findings(page(box(656, true), `${WHITE} ${PAID}`))).toContainEqual(expect.stringContaining('"The fee is 85 pounds a season." lies under a filled box set on the page as a note'));
    expect(await findings(page(field(656), `${WHITE}`, true))).toContainEqual(expect.stringContaining('"The fee is 85 pounds a season." lies under the new field'));
    expect(await findings(page(box(656, true), `/Half gs ${WHITE}`))).toEqual([]);
    expect(await findings(page(box(656, true), "1 0 0 RG 0 0 230 20 re S"))).toEqual([]);
  });

  const FILLED = `/Tx BMC ${WHITE} BT /F 10 Tf 2 6 Td (90 pounds) Tj ET EMC`;
  it("names no row of dots and no printed line under a new field or a text box, and the words that one of them lies over too", async () => {
    for (const leader of [".".repeat(60), "_".repeat(30)]) {
      const print = words(72, 392, leader);
      expect(await findings(page(field(396), FILLED, true, print), page("", "", false, print))).toEqual([]);
      expect(await findings(page(box(396, true), `${WHITE} ${PAID}`, false, print), page("", "", false, print))).toEqual([]);
      const told = words(72, 392, `The boat is called ${leader}`);
      expect(await findings(page(field(396), FILLED, true, told), page("", "", false, told))).toEqual([expect.stringMatching(/"The boat is called .* lies under the new field "Fee"/u)]);
    }
  });

  it("names no pale hint in the place where a new field stands, and the words set there as all others are", async () => {
    const hint = (grey: number, label = 20): string => `${grey} g ${words(200, 392, "DD / MM / YYYY")} 0 g ${words(label, 392, "Arrival")}`;
    const under = async (print: string): Promise<string[]> => findings(page(field(396), FILLED, true, print), page("", "", false, print));
    expect(await under(hint(0.6))).toEqual([]);
    expect(await under(hint(0))).toEqual([expect.stringMatching(/"DD \/ MM \/ YYYY" lies under the new field/u)]);
    expect(await under(hint(0.6, 80))).toEqual([expect.stringMatching(/"Arrival.* lies under the new field/u)]);
  });

  it("does not take a form's own field for a new one where a copy of its pages names it otherwise", async () => {
    const form = (name: string, y = 656): Uint8Array => page(field(y).replace("/T (fee)", `/T (${name})`), WHITE, true);
    expect(await findings(form("fee"), form("letter.fee"))).toEqual([]);
    expect(await findings(form("fee"), form("letter.fee", 400))).toContainEqual(expect.stringContaining("lies under the new field"));
  });

  it("names a line that the edge of a box with a ground of its own runs through, and none that it only touches", async () => {
    const at = async (y: number): Promise<string[]> => (await findings(page(box(y, true), `${WHITE} ${PAID}`))).filter((l) => l.includes("in part"));
    const CUT = ['- page 1: the ground of the box "Paid in April", set on the page as a note, covers "The fee is 85 pounds a season." in part. Make the box smaller, or move it clear of that line.'];
    // The line's letters stand from 662 to 669, their tails down to 660.
    expect(await at(666)).toEqual(CUT);
    expect(await at(669)).toEqual([]);
    expect(await at(664 - 20)).toEqual(CUT);
    expect(await at(661 - 20)).toEqual([]);
  });
});
