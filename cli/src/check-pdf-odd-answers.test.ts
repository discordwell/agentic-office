// ao check on answers of a PDF's form that nobody means: Yes and No both ticked, a day in another order than its field
// asks for, and a program's word for no value.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { formOf } from "./testing/pdf-form.ts";

afterEach(removeCopies);

const findings = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

/** Two questions with a box each for Yes and No, side by side, or one under the other; `on`: the boxes that are ticked, from 0. */
function asked(on: readonly number[], isUnder = false): string {
  const FIRST = 6;
  const refs = [0, 1, 2, 3].map((k) => `${FIRST + k} 0 R`).join(" ");
  const at = (k: number): { x: number; y: number } => (isUnder ? { x: 300, y: 700 - 80 * Math.floor(k / 2) - 20 * (k % 2) } : { x: 300 + 60 * (k % 2), y: 700 - 80 * Math.floor(k / 2) });
  const words = (x: number, y: number, t: string): string => `BT /F1 11 Tf ${x} ${y} Td (${t}) Tj ET`;
  return written(
    "Berth.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DR << /Font << /Helv 5 0 R >> >> >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [${refs}] >>`,
      stream("", [words(72, 703, "Have you a key?"), words(72, 623, "Is there a dog on board?"), ...[0, 1, 2, 3].map((k) => words(at(k).x + 16, at(k).y + 3, k % 2 === 0 ? "Yes" : "No"))].join("\n")),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      ...[0, 1, 2, 3].map((k) => {
        const { x, y } = at(k);
        const state = on.includes(k) ? "/On" : "/Off";
        return `<< /Type /An#6eot /Sub#74ype /Widget /P 3 0 R /FT /Btn /T (box${k}) /TU (${k % 2 === 0 ? "Yes" : "No"}) /V ${state} /AS ${state} /F 4 /Re#63t [${x} ${y} ${x + 12} ${y + 12}] /AP << /N << /On 10 0 R /Off 11 0 R >> >> >>`;
      }),
      stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 12 12]", "2 2 m 10 10 l S 2 10 m 10 2 l S"),
      stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 12 12]", ""),
    ]),
  );
}

it("names a question whose Yes and No are both ticked, side by side or one under the other", async () => {
  expect(await findings(asked([0, 2, 3]), asked([]))).toEqual([
    '- page 1 ("Is there a dog on board? Yes No"): Yes and No are both ticked. Leave the tick at the one that is meant; where nothing says which, take both off and ask in your reply.',
  ]);
  expect(await findings(asked([0, 1, 3], true), asked([], true))).toEqual([expect.stringMatching(/^- page 1 \("Have you a key\? Yes"\): Yes and No are both ticked\./u)]);
  for (const isUnder of [false, true]) expect(await findings(asked([0, 3], isUnder), asked([], isUnder))).toEqual([]);
  // As the file held it.
  expect(await findings(asked([0, 2, 3]), asked([2, 3]))).toEqual([]);
});

const form = (day: string, boat = "Curlew", tip = "First day (dd/mm/yyyy)"): string =>
  written("Berth.pdf", formOf([{ name: "First day", tip, value: day, drawn: day }, { name: "Boat", value: boat, drawn: boat }]));

it("names a day in another order than its field asks for, and none that may be either", async () => {
  const blank = form("", "");
  for (const day of ["05/31/2031", "2031-05-31", "2031/05/31"])
    expect(await findings(form(day), blank)).toEqual([`- the form: "First day" holds "${day}", where the field asks for dd/mm/yyyy. Write the day in that order.`]);
  for (const day of ["31/05/2031", "05/06/2031", "31.05.2031", "31 May 2031", "05/2031"]) expect(await findings(form(day), blank)).toEqual([]);
  expect(await findings(form("31/05/2031", "Curlew", "First day (MM/DD/YYYY)"), blank)).toEqual([expect.stringContaining('holds "31/05/2031", where the field asks for MM/DD/YYYY')]);
  expect(await findings(form("05/31/2031"), form("05/31/2031", ""))).toEqual([]);
});

it("names a program's word for no value in a field, and not the word None, which answers", async () => {
  expect(await findings(form("31/05/2031", "nan"), form("", ""))).toEqual([
    '- the form: "Boat" holds "nan", as a program writes it. Write what the request or the file gives there, or leave it empty and name it in your reply.',
  ]);
  expect(await findings(form("31/05/2031", "None"), form("", ""))).toEqual([]);
});
