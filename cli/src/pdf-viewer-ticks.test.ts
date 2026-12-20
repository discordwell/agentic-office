// A form that asks each viewer to draw its fields (/NeedAppearances) keeps the key where a field the save does not
// fill shows its value only where a viewer draws it. Poppler (Evince, Okular, pdftoppm) then draws a ticked box itself,
// its mark in ZapfDingbats by the name /ZaDb whatever the box's /DA names, and draws no mark where the form's fonts
// (/DR /Font) are an object of their own without that name: a save that ticks a box there gives them /ZaDb, and
// changes nothing of the form where it ticks none, the /DR holds its fonts itself, or a signature covers the form.
// A key such as /R#65ct holds one letter as # and its hex code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { spawnSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lastBody, pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LOOK = "/Type /XObject /Sub#74ype /Form /BBox [0 0 12 12]";
const HELVETICA =
  "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
/** A text field holding a name, with no look of its own: only a viewer that draws the field shows it. */
const LANE =
  "<< /FT /Tx /T (lane) /TU (Mossholt lane) /V (Brannoc Ilsley) /DA (0 g /Helv 10 Tf) /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [200 720 400 736] >>";
const box = (name: string, y: number): string =>
  `<< /FT /Btn /T (${name.toLowerCase()}) /TU (${name}) /V /Off /AS /Off /DA (0 g /Helv 0 Tf) /MK << /CA (4) >> /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [300 ${y} 312 ${y + 12}] /AP << /N << /Yes 10 0 R /Off 11 0 R >> >> >>`;
const PRINTED = [
  "BT /F1 14 Tf 72 760 Td (Wexcombe candle night) Tj ET",
  "BT /F1 10 Tf 72 724 Td (Mossholt lane) Tj ET",
  "BT /F1 10 Tf 72 702 Td (Taper) Tj ET",
  "BT /F1 10 Tf 72 672 Td (Shawl) Tj ET",
  "0 G 0.5 w 300 700 12 12 re 300 670 12 12 re S",
].join("\n");

/**
 * A Letter page with a name and two boxes, whose form keeps its fonts, Helvetica alone, in one object the page's
 * resources name too. `more` is one more field, object 12, and the objects after it.
 */
const sheet = (more: readonly string[] = []): Uint8Array => {
  const fields = more.length > 0 ? "5 0 R 6 0 R 7 0 R 12 0 R" : "5 0 R 6 0 R 7 0 R";
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${fields}] /NeedAppearances true /DR << /Font 9 0 R >> /DA (/Helv 0 Tf 0 g) >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font 9 0 R >> /Annots [${fields}] >>`,
    stream("", PRINTED.replaceAll("/F1", "/Helv")),
    LANE,
    box("Taper", 700),
    box("Shawl", 670),
    HELVETICA,
    "<< /Helv 8 0 R >>",
    stream(LOOK, "q 0 G 1.2 w 2 6 m 5 2 l 10 10 l S Q"),
    stream(LOOK, ""),
    ...more,
  ]);
};

/**
 * A Letter page with a name and a pair of radio buttons, whose /AcroForm is an object of its own and whose fonts are
 * `fonts`: "13 0 R", an object of their own, or the list itself.
 */
const pairSheet = (fonts: string): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 8 0 R >> >> /Annots [6 0 R 9 0 R 10 0 R] >>",
    stream("", PRINTED.replace("(Taper)", "(Sloe)").replace("(Shawl)", "(Thistle)")),
    `<< /Fields [6 0 R 7 0 R] /NeedAppearances true /DR << /Font ${fonts} >> >>`,
    LANE,
    "<< /FT /Btn /Ff 49152 /T (berry) /TU (Berry) /V /Off /Kids [9 0 R 10 0 R] >>",
    HELVETICA,
    "<< /Parent 7 0 R /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [300 700 312 712] /AS /Off /DA (0 g /Helv 0 Tf) /MK << /CA (l) >> /AP << /N << /sloe 11 0 R /Off 12 0 R >> >> >>",
    "<< /Parent 7 0 R /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [300 670 312 682] /AS /Off /DA (0 g /Helv 0 Tf) /MK << /CA (l) >> /AP << /N << /thistle 11 0 R /Off 12 0 R >> >> >>",
    stream(LOOK, "q 0 g 6 6 m 9 6 l 9 9 l 6 9 l f Q"),
    stream(LOOK, ""),
    "<< /Helv 8 0 R >>",
  ]);

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

/** Opens the form, sets the value on fields.md's line for `label` to `value`, saves, and gives the save's words. */
async function saved(file: string, label: string, value: string): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const text = readFileSync(fieldsPath(file), "utf8");
  const at = new RegExp(`^(\\{\\w+\\} ${label}[^[:\\n]*(?:\\[[^\\]\\n]*\\])?:).*$`, "mu");
  const next = text.replace(at, `$1 ${value}`);
  expect(next).not.toBe(text);
  writeFileSync(fieldsPath(file), next);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(/Saved/u);
  return said.text;
}

/** The font a font list's /ZaDb names, by the saved file's last revision of each; "" when it names none. */
function zaDbIn(file: string, list: number): string {
  const bytes = readFileSync(file);
  const ref = /\/ZaDb\s+(\d+)\s+0\s+R/u.exec(lastBody(bytes, list))?.[1];
  return ref === undefined ? "" : lastBody(bytes, Number(ref));
}

const drawn = spawnSync("pdftoppm", ["-v"]).error === undefined;

/** Dark pixels pdftoppm draws inside a 12 pt box whose lower left corner is (x, y) on a 792 pt page, 3 pt in. */
function inkIn(file: string, x: number, y: number): number {
  const out = join(dirname(file), "box");
  const at = ["-x", `${(x + 3) * 2}`, "-y", `${(792 - y - 9) * 2}`, "-W", "12", "-H", "12"];
  const r = spawnSync("pdftoppm", ["-r", "144", ...at, "-gray", "-singlefile", file, out]);
  expect(r.status).toBe(0);
  const pgm = readFileSync(`${out}.pgm`);
  // A binary PGM: "P5", width, height and the largest value, each ended by one white space, then a byte a pixel.
  let ends = 0;
  let i = 0;
  while (ends < 4 && i < pgm.length) if (/\s/u.test(String.fromCharCode(pgm[i++] ?? 0))) ends++;
  return [...pgm.subarray(i)].filter((p) => p < 128).length;
}

describe("a box ticked on a form that asks viewers to draw its fields and keeps the key", () => {
  it("is drawn ticked by a viewer that draws the box itself, as the form's fonts then hold /ZaDb", async () => {
    const file = written("Candle night.pdf", sheet());
    const said = await saved(file, "Taper", "checked");
    expect(said).toMatch(/Taper: unchecked → checked/u);
    if (drawn) {
      expect(inkIn(file, 300, 700)).toBeGreaterThan(10);
      expect(inkIn(file, 300, 670)).toBe(0);
    }
    expect(lastBody(readFileSync(file), 1)).toMatch(/\/NeedAppearances\s+true/u);
    expect(zaDbIn(file, 9)).toMatch(/\/BaseFont\s*\/ZapfDingbats/u);
    expect(lastBody(readFileSync(file), 9)).toMatch(/\/Helv\s+8\s+0\s+R/u);
  });

  it("is drawn chosen where the /AcroForm and its fonts are objects of their own", async () => {
    const file = written("Berries.pdf", pairSheet("13 0 R"));
    await saved(file, "Berry", "sloe");
    if (drawn) {
      expect(inkIn(file, 300, 700)).toBeGreaterThan(10);
      expect(inkIn(file, 300, 670)).toBe(0);
    }
    expect(lastBody(readFileSync(file), 5)).toMatch(/\/NeedAppearances\s+true/u);
    expect(zaDbIn(file, 13)).toMatch(/\/BaseFont\s*\/ZapfDingbats/u);
  });

  it("is drawn chosen, and the form left as it was, where the /DR holds its font list itself", async () => {
    const file = written("Berries.pdf", pairSheet("<< /Helv 8 0 R >>"));
    await saved(file, "Berry", "sloe");
    if (drawn) expect(inkIn(file, 300, 700)).toBeGreaterThan(10);
    expect(lastBody(readFileSync(file), 5)).toMatch(
      /\/DR\s*<<\s*\/Font\s*<<\s*\/Helv 8 0 R\s*>>\s*>>/u,
    );
  });

  it("leaves the form's fonts as they were where the save ticks no box", async () => {
    const file = written("Candle night.pdf", sheet());
    await saved(file, "Mossholt lane", "Brannoc Ilsley Dellow");
    expect(lastBody(readFileSync(file), 9)).toMatch(/^<<\s*\/Helv\s+8\s+0\s+R\s*>>$/u);
  });

  it("leaves the /AcroForm and its fonts as they were on a form a signature covers", async () => {
    const signed = [
      "<< /FT /Sig /T (signed) /V 13 0 R /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [200 600 320 630] >>",
      "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /ByteRange [0 10 20 10] /Contents <00> >>",
    ];
    const file = written("Candle night.pdf", sheet(signed));
    const before = readFileSync(file, "latin1");
    await saved(file, "Taper", "checked");
    const bytes = readFileSync(file);
    expect(lastBody(bytes, 1)).toBe(lastBody(Buffer.from(before, "latin1"), 1));
    expect(lastBody(bytes, 9)).toMatch(/^<<\s*\/Helv\s+8\s+0\s+R\s*>>$/u);
  });
});
