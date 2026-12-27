// ao check on a PDF whose form is gone: nothing is said where it was flattened, its answers printed in their places and
// no field left, and the fields are named where an answer went with them or a field's box is still there.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const PRINT = [words(72, 100, "Skipper"), words(72, 140, "Boat"), words(72, 180, "Nights"), words(72, 240, "Pay at the harbour office before you leave.")];
const FONT = "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
const NAMES = ["Skipper", "Boat", "Nights"];
const MISSING = expect.stringMatching(/form fields .* (?:are|is) gone/u);

/** The page with these words added to its print; with `fields`, each name's answer in a field beside it. */
function berth(added: readonly string[], fields?: Readonly<Record<string, string>>, listed = true): Uint8Array {
  const all = fields === undefined ? "" : NAMES.map((_, i) => `${6 + 2 * i} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${fields === undefined || !listed ? "" : ` /AcroForm << /Fields [${all}] /DR << /Font << /F 5 0 R >> >> >>`} >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${all}] >>`,
    stream("", [...PRINT, ...added].join("\n")),
    FONT,
    ...(fields === undefined ? [] : NAMES).flatMap((name, i) => {
      const [y, answer] = [686 - 40 * i, fields?.[name] ?? ""];
      return [
        `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (${name}) /TU (${name}) /V (${answer}) /DA (/F 10 Tf 0 g) /Re#63t [150 ${y} 350 ${y + 18}] /F 4 /AP << /N ${7 + 2 * i} 0 R >> >>`,
        stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 200 18] /Resources << /Font << /F 5 0 R >> >>", `/Tx BMC BT /F 10 Tf 2 5 Td (${answer}) Tj ET EMC`),
      ];
    }),
  ]);
}
const ANSWERS = [words(152, 101, "Nils Aldous"), words(152, 141, "Tern")];

async function findings(now: Uint8Array, old: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Berth.pdf", now), "--against", written("Berth, as it was.pdf", old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("says nothing of a form flattened with its answers printed, filled in before or with the same change", async () => {
  expect(await findings(berth(ANSWERS), berth([], { Skipper: "Nils Aldous", Boat: "Tern" }))).toEqual([]);
  expect(await findings(berth(ANSWERS), berth([], {}))).toEqual([]);
});

it("names the fields where no answer is printed, or one the form held is not", async () => {
  expect(await findings(berth([]), berth([], {}))).toContainEqual(MISSING);
  expect(await findings(berth(ANSWERS.slice(0, 1)), berth([], { Skipper: "Nils Aldous", Boat: "Tern" }))).toContainEqual(MISSING);
});

it("names them where their boxes are still on the page and no form lists them", async () => {
  expect(await findings(berth(ANSWERS, { Skipper: "Nils Aldous" }, false), berth([], { Skipper: "Nils Aldous" }))).toContainEqual(MISSING);
});

/** A page of three tick boxes, the first two ticked: as fields, or, `flat`, their looks drawn on the page but those of `lost`. */
function ticks(flat: boolean, lost: readonly number[] = []): Uint8Array {
  const all = [0, 1, 2];
  const look = (on: boolean): string => stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 14 14]", `q 0.5 0.5 13 13 re S${on ? " 3 7 m 6 3 l 11 11 l S" : ""} Q`);
  const drawn = all.filter((k) => !lost.includes(k)).map((k) => `q 1 0 0 1 50 ${690 - 40 * k} cm /Box${k === 2 ? 2 : 1} Do Q`);
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${flat ? "" : " /AcroForm << /Fields [8 0 R 9 0 R 10 0 R] >>"} >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> /XObject << ${flat && drawn.length > 0 ? "/Box1 6 0 R /Box2 7 0 R" : ""} >> >> /Annots [${flat ? "" : "8 0 R 9 0 R 10 0 R"}] >>`,
    stream("", [...PRINT, ...(flat ? drawn : [])].join("\n")),
    FONT,
    look(true),
    look(false),
    ...(flat ? [] : all.map((k) => `<< /Type /An#6eot /Sub#74ype /Widget /P 3 0 R /FT /Btn /T (${NAMES[k] ?? ""}) /V /${k < 2 ? "Yes" : "Off"} /AS /${k < 2 ? "Yes" : "Off"} /Re#63t [50 ${690 - 40 * k} 64 ${704 - 40 * k}] /F 4 /AP << /N << /Yes 6 0 R /Off 7 0 R >> >> >>`)),
  ]);
}

it("says nothing of ticks and empty boxes that are drawn on the page as their fields showed them", async () => {
  expect(await findings(ticks(true), ticks(false))).toEqual([]);
  expect(await findings(ticks(true, [0, 1, 2]), ticks(false))).toContainEqual(MISSING);
});

it("says nothing of answers printed in their places while other fields are left to fill in, and names one that went", async () => {
  const [all, one] = [{ Skipper: "Nils Aldous", Boat: "Tern", Nights: "" }, (more: readonly string[]): Uint8Array => berth(more, all, true)];
  /** The form with but its last field left. */
  const left = (more: readonly string[]): Uint8Array => new Uint8Array(Buffer.from(Buffer.from(one(more)).toString("latin1").replaceAll("6 0 R 8 0 R 10 0 R", "10 0 R            "), "latin1"));
  expect(await findings(left(ANSWERS), one([]))).toEqual([]);
  expect(await findings(left(ANSWERS.slice(0, 1)), one([]))).toContainEqual(expect.stringMatching(/the form field "Boat" is gone/u));
});
