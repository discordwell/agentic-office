// A box or radio button a save turns on draws its mark by itself: the look of the state it shows has every font its
// drawing names in its own /Resources, or draws its mark as a path. A form may give that look no resources and leave
// its font to the form's /DR, with NeedAppearances set, as other tools write it; PDFKit, Preview's engine, reads a
// look's fonts from its own resources only and draws no mark from such a look. One look several boxes share is mended
// once, for all of them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LOOK = "/Type /XObject /Subtype /Form /BBox [0 0 10 10]";
const box = (name: string, y: number, on: number): string =>
  `<< /FT /Btn /T (${name.toLowerCase()}) /TU (${name}) /V /Off /AS /Off /DA (/ZaDb 0 Tf 0 g) /MK << /CA (4) >> /Subtype /Widget /P 3 0 R /F 4 /Rect [300 ${y} 310 ${y + 10}] /AP << /N << /Yes ${on} 0 R /Off 14 0 R >> >> >>`;
const button = (state: string, y: number, on: number): string =>
  `<< /Parent 10 0 R /Subtype /Widget /P 3 0 R /F 4 /Rect [300 ${y} 310 ${y + 10}] /AS /Off /DA (/ZaDb 0 Tf 0 g) /MK << /CA (l) >> /AP << /N << /${state} ${on} 0 R /Off 14 0 R >> >> >>`;

/**
 * A Letter page of three boxes and a pair of radio buttons. Gate and Fence share one on look that draws ZapfDingbats
 * from the form's /DR, with no resources of its own; Lamp's names a font the form does not hold either; each radio
 * button's draws a dot from the /DR's ZapfDingbats.
 */
const garden = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R 8 0 R 9 0 R 10 0 R] /NeedAppearances true /DR << /Font << /ZaDb 5 0 R /Helv 6 0 R >> >> /DA (/Helv 0 Tf 0 g) >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> >> /Annots [7 0 R 8 0 R 9 0 R 11 0 R 12 0 R] >>",
    stream(
      "",
      [
        ...[
          ["Gate mended", 702],
          ["Fence painted", 672],
          ["Lamp working", 642],
          ["Gravel path", 612],
          ["Paved path", 582],
        ].map(([s, y]) => `BT /F1 10 Tf 72 ${y} Td (${s}) Tj ET`),
        "0 0 0 RG 0.5 w 300 700 10 10 re 300 670 10 10 re 300 640 10 10 re S",
      ].join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /ZapfDingbats >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    box("Gate", 700, 13),
    box("Fence", 670, 13),
    box("Lamp", 640, 15),
    "<< /FT /Btn /Ff 49152 /T (path) /TU (Path) /V /Off /Kids [11 0 R 12 0 R] >>",
    button("Gravel", 610, 16),
    button("Paved", 580, 17),
    stream(LOOK, "q 0 g BT /ZaDb 8 Tf 1.6 1.8 Td (4) Tj ET Q"),
    stream(LOOK, ""),
    stream(LOOK, "q 0 g BT /Zx 8 Tf 1.6 1.8 Td (4) Tj ET Q"),
    stream(LOOK, "q 0 g BT /ZaDb 8 Tf 1.9 1.8 Td (l) Tj ET Q"),
    stream(LOOK, "q 0 g BT /ZaDb 8 Tf 1.9 1.8 Td (l) Tj ET Q"),
  ]);

/** Each object's body at its last definition in the file. */
function objectsOf(file: string): Map<number, string> {
  const out = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    out.set(Number(m[1]), m[2] ?? "");
  return out;
}

/**
 * What the look of the state a widget shows draws by itself: whether it paints, and the fonts its drawing names that
 * its own /Resources lack.
 */
function drawnAlone(objects: ReadonlyMap<number, string>, widget: number) {
  const body = objects.get(widget) ?? "";
  const state = /\/AS\s*\/([^\s/<>()[\]]+)/u.exec(body)?.[1] ?? "Off";
  const n = /\/N\s*<<([^>]*)>>/u.exec(body)?.[1] ?? "";
  const ref = new RegExp(`/${state}\\s+(\\d+)\\s+0\\s+R`, "u").exec(n)?.[1];
  const look = objects.get(Number(ref)) ?? "";
  const data = /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(look)?.[1] ?? "";
  const own = /\/Font\s*<<([^>]*)>>/u.exec(look.split("stream")[0] ?? "")?.[1] ?? "";
  const named = [...data.matchAll(/\/([^\s/<>()[\]]+)\s+[\d.]+\s+Tf\b/gu)].map((m) => m[1] ?? "");
  return {
    state,
    paints: /(?:^|\s)(?:Tj|TJ|f|S|B)(?=\s|$)/u.test(data),
    lacking: named.filter((f) => !new RegExp(`/${f}\\b`, "u").test(own)),
  };
}

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

/** The fields.md line that names `label`, given `value` after its colon. */
function setValue(file: string, label: string, value: string): void {
  const text = readFileSync(fieldsPath(file), "utf8");
  const want = label.toLowerCase();
  const line =
    text.split("\n").find((l) => l.startsWith("{") && l.toLowerCase().includes(want)) ?? "";
  const k = line.lastIndexOf(":");
  if (line === "" || k < 0) throw new Error(`fields.md has no line for ${label}`);
  writeFileSync(fieldsPath(file), text.replace(line, `${line.slice(0, k + 1)} ${value}`));
}

it("draws the mark of each box and radio button it turns on with the look's own resources", async () => {
  const file = written("Garden.pdf", garden());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  for (const label of ["Gate", "Fence", "Lamp"]) setValue(file, label, "checked");
  setValue(file, "Path", "Paved");
  const said = await runAo(["save", file], {});
  expect({ exit: said.exit, unwritten: /not written/iu.test(said.text) }).toEqual({
    exit: 0,
    unwritten: false,
  });
  const objects = objectsOf(file);
  const drawn = [7, 8, 9, 12].map((w) => drawnAlone(objects, w));
  expect(drawn).toEqual([
    { state: "Yes", paints: true, lacking: [] },
    { state: "Yes", paints: true, lacking: [] },
    { state: "Yes", paints: true, lacking: [] },
    { state: "Paved", paints: true, lacking: [] },
  ]);
  // The radio button not chosen stays off.
  expect(drawnAlone(objects, 11).state).toBe("Off");
});
