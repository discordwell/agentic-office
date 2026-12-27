// ao check on the amounts of a PDF's form that its own sums read: stored as they show, "$1,250.00", they count for
// nothing at the next entry, so they are named, and a plain number, or an amount that no sum reads, is not.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const said = async (now: string, old: string): Promise<string[]> => (await runAo(["check", now, "--against", old], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

const MONEY = "/F << /S /JavaScript /JS (AFNumber_Format\\(2, 0, 0, 0, \"$\", true\\);) >>";
const SUM = '/C << /S /JavaScript /JS (AFSimple_Calculate\\("SUM", new Array \\("moorings", "winch"\\)\\);) >>';

/** Two amounts, their total, and a deposit that no sum reads; `summed`: whether the total works itself out. */
function dues(values: readonly [moorings: string, winch: string, total: string, deposit: string], shown = values, summed = true): string {
  const names = ["Moorings", "Winch", "Total", "Deposit"];
  const refs = names.map((_, k) => `${6 + 2 * k} 0 R`).join(" ");
  return written(
    "Dues.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DR << /Font << /Helv 5 0 R >> >> >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [${refs}] >>`,
      stream("", names.map((name, k) => `BT /F1 11 Tf 72 ${700 - 30 * k} Td (${name}) Tj ET`).join("\n")),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      ...names.flatMap((name, k) => [
        `<< /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (${name.toLowerCase()}) /TU (${name}) /V (${values[k] ?? ""}) /DA (/Helv 11 Tf 0 g) /F 4 /Re#63t [140 ${694 - 30 * k} 400 ${712 - 30 * k}] /AA << ${MONEY} ${summed && name === "Total" ? SUM : ""} >> /AP << /N ${7 + 2 * k} 0 R >> >>`,
        stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 260 18] /Resources << /Font << /Helv 5 0 R >> >>", (shown[k] ?? "") === "" ? "/Tx BMC EMC" : `/Tx BMC q BT /Helv 11 Tf 2 5 Td (${shown[k] ?? ""}) Tj ET Q EMC`),
      ]),
    ]),
  );
}
const SHOWN = ["$1,250.00", "$80.50", "$1,330.50", "$200.00"] as const;
const blank = (): string => dues(["", "", "", ""]);

it("names the amounts that a form's own sums read and that are stored as they show", async () => {
  expect(await said(dues(SHOWN), blank())).toEqual([
    '- the form: 2 fields store their amount as it shows ("Moorings" and "Winch"): "Moorings" stores "$1,250.00", which the form\'s own sums do not read as that number: the next entry in the form sets its totals wrong. Store the plain number, 1250.00 there, as the value (/V), and leave what the fields show (/AP) as it is (pymupdf, after `w.update()`: `doc.xref_set_key(w.xref, "V", "(1250.00)")`).',
  ]);
  expect(await said(dues(["1,250", "80.5", "1330.50", "200.00"], SHOWN), blank())).toEqual([expect.stringContaining('"Moorings" stores "1,250", which the form\'s own sums do not read')]);
});

it("says nothing of plain numbers, of a form that adds nothing up, nor of what the form held before", async () => {
  expect(await said(dues(["1250.00", "80.5", "1330.50", "200.00"], SHOWN), blank())).toEqual([]);
  expect(await said(dues(["1250", "80.50", "1330.50", "$200.00"], SHOWN), blank())).toEqual([]);
  expect(await said(dues(SHOWN, SHOWN, false), dues(["", "", "", ""], undefined, false))).toEqual([]);
  expect(await said(dues(SHOWN), dues([SHOWN[0], SHOWN[1], "", ""]))).toEqual([]);
});
