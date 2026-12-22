// ao check on a form that holds its answers twice, in its fields and in its XFA data: answers written into the fields
// alone are named, as Acrobat goes by the data, and none that both hold or that a form with no such data has.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** What a form holds: `fields`, by its fields; `data`, by its XFA data, null for a form with none. */
interface Held {
  readonly fields?: readonly [skipper: string, boat: string];
  readonly data?: readonly [skipper: string, boat: string] | null;
  readonly ticked?: boolean;
  readonly power?: string;
}

function berth({ fields = ["", ""], data = ["", ""], ticked = false, power = "0" }: Held): string {
  const template = `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/"><subform name="form1"><field name="SKIPPER"/><field name="BOAT"/><field name="POWER"><ui><checkButton/></ui><items><integer>1</integer><integer>0</integer></items></field></subform></template>`;
  const datasets = `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><form1><SKIPPER>${data?.[0] ?? ""}</SKIPPER><BOAT>${data?.[1] ?? ""}</BOAT><POWER>${power}</POWER></form1></xfa:data></xfa:datasets>`;
  const look = (words: string): string => stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 200 18] /Resources << /Font << /F 7 0 R >> >>", words === "" ? "" : `/Tx BMC BT /F 10 Tf 2 5 Td (${words}) Tj ET EMC`);
  const label = (y: number, words: string): string => `BT /F 10 Tf 72 ${y} Td (${words}) Tj ET`;
  return written(
    "Berth.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [8 0 R]${data === null ? "" : " /XFA [(template) 5 0 R (datasets) 6 0 R]"} /DR << /Font << /F 7 0 R >> >> >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 7 0 R >> >> /Annots [9 0 R 10 0 R 11 0 R] >>",
      stream("", [label(691, "Skipper"), label(651, "Boat"), label(611, "Shore power")].join("\n")),
      stream("", template),
      stream("", datasets),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      "<< /T (form1[0]) /Kids [9 0 R 10 0 R 11 0 R] >>",
      ...["SKIPPER", "BOAT"].map((name, i) => `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /Parent 8 0 R /FT /Tx /T (${name}[0]) /V (${fields[i] ?? ""}) /DA (/F 10 Tf 0 g) /Re#63t [150 ${686 - 40 * i} 350 ${704 - 40 * i}] /F 4 /AP << /N ${12 + i} 0 R >> >>`),
      `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /Parent 8 0 R /FT /Btn /T (POWER[0]) /V /${ticked ? "1" : "Off"} /AS /${ticked ? "1" : "Off"} /Re#63t [150 606 164 620] /F 4 /AP << /N << /1 14 0 R /Off 15 0 R >> >> >>`,
      look(fields[0]),
      look(fields[1]),
      stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 14 14]", "2 2 m 12 12 l S"),
      stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 14 14]", ""),
    ]),
  );
}

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const FIX = "Take the key /XFA out of the file's /AcroForm dictionary, so that every program goes by the fields.";
const FILLED = ["Nils Aldous", "Tern"] as const;

it("names the answers that a form's fields hold and its XFA data does not, by itself or against the form unfilled", async () => {
  const two = `- the form: Acrobat and Adobe Reader do not show the 2 answers to "Skipper" and "Boat", though a browser does: they go by the form's XFA part, which does not hold them. ${FIX}`;
  expect(await findings(berth({ fields: FILLED }), berth({}))).toEqual([two]);
  expect(await findings(berth({ fields: FILLED }))).toEqual([two]);
});

it("names an answer changed, and a box ticked, while the XFA data stayed as it was", async () => {
  const was = berth({ fields: FILLED, data: FILLED });
  expect(await findings(berth({ fields: ["Nils Aldous", "Grey Heron"], data: FILLED, ticked: true }), was)).toEqual([expect.stringContaining('do not show the 2 answers to "Boat" and "Shore power"')]);
});

it("says nothing where the data holds the answers too, the form has no XFA part, or it stood so before", async () => {
  expect(await findings(berth({ fields: FILLED, data: FILLED, ticked: true, power: "1" }), berth({}))).toEqual([]);
  expect(await findings(berth({ fields: FILLED, data: null }), berth({}))).toEqual([]);
  expect(await findings(berth({ fields: FILLED }), berth({ fields: FILLED }))).toEqual([]);
});
