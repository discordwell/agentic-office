// ao new <file.docx> --from <file.pdf>: what a form's fields hold is words of the Word file where each field stands, a box
// to tick a sign, ticked or not, and the receipt says so and names the fields that hold nothing. The form is drawn here
// by hand: printed labels, fields over them with no words of their own in the page's content.
import { readFileSync } from "node:fs";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterAll(removeCopies);
const HIGH = 792;

/** A field's widget: its keys, and its box from the page's top left corner. */
const field = (keys: string, x0: number, y0: number, x1: number, y1: number): string =>
  `<< /Type /Ann#6Ft /Sub#74ype /Widget /F 4 /P 3 0 R /DA (/Helv 10 Tf 0 g) /R#65ct [${x0} ${HIGH - y1} ${x1} ${HIGH - y0}] ${keys} >>`;

const FIELDS = [
  field("/FT /Tx /T (who) /V (Odo Pelt)", 130, 98, 330, 114),
  field("/FT /Tx /T (berth) /V (Slip 14)", 130, 128, 230, 144),
  field("/FT /Ch /Ff 131072 /T (size) /Opt [[(s) (Small)] [(l) (Large)]] /V (l)", 330, 128, 430, 144),
  field("/FT /Tx /Ff 4096 /T (why) /V (She leaks a little at the stern and is to lie where the crane can reach her.)", 72, 178, 500, 230),
  field("/FT /Btn /T (paid) /V /Yes /AS /Yes /AP << /N << /Yes 12 0 R /Off 12 0 R >> >>", 72, 248, 82, 258),
  field("/FT /Btn /T (cover) /V /Off /AS /Off /AP << /N << /Yes 12 0 R /Off 12 0 R >> >>", 72, 268, 82, 278),
  field("/FT /Tx /T (day)", 130, 296, 230, 312),
];

const form = (): Uint8Array =>
  pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${FIELDS.map((_, k) => `${5 + k} 0 R`).join(" ")}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 13 0 R >> >> >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 13 0 R >> >> /Annots [${FIELDS.map((_, k) => `${5 + k} 0 R`).join(" ")}] >>`,
    stream(
      "",
      [
        words(72, 72, "Ask for a berth", "F 16"),
        words(72, 110, "Name:"),
        words(72, 140, "Berth:"),
        words(280, 140, "Boat size:"),
        words(72, 172, "Why this berth"),
        words(90, 256, "The fee is paid"),
        words(90, 276, "The boat has a cover"),
        words(72, 308, "Day:"),
        rule(130, 114, 330, 114),
      ].join("\n"),
    ),
    ...FIELDS,
    stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 10 10]", "0 0 10 10 re S"),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

describe("a filled form", () => {
  let body: string[] = [];
  let said = "";
  beforeAll(async () => {
    const pdf = written("berth.pdf", form());
    const docx = pdf.replace(/\.pdf$/u, ".docx");
    const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
    expect(out.exit, out.text).toBe(0);
    said = out.text;
    body = readFileSync(`${docx}.ao/body.md`, "utf8").split("\n").map((l) => l.replace(/^\{\w+\} (?:\[[^\]]*\] )?/u, ""));
  }, 120_000);

  it("holds each value after its label, one under its label in a paragraph of its own", () => {
    const text = body.join("\n");
    expect(text).toContain("Name: Odo Pelt");
    expect(text).toContain("Berth: Slip 14");
    expect(text).toContain("Boat size: Large");
    expect(body.indexOf("She leaks a little at the stern and is to lie where the crane can reach her.")).toBe(
      body.indexOf("Why this berth") + 1,
    );
  });

  it("holds each box to tick before its words, ticked or not", () => {
    expect(body).toContain("\u2612 The fee is paid");
    expect(body).toContain("\u2610 The boat has a cover");
  });

  it("says that the values are words now, and which field holds none", () => {
    expect(said).toContain(
      'A Word file takes no form fields from a PDF: 4 values and 2 boxes to tick (\u2612 ticked, \u2610 not) are words in it, each where its field stood. 1 field with no value: "Day".',
    );
  });
});
