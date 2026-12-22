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
