// ao check on a form whose fields a script left blank and answered on the page: named with the words that stand there,
// where they stand in a field's box or beside three of them, and not where a field was filled or the form's wording changed.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const ROWS = ["Buoys", "Ropes", "Lamps", "Hooks"];
/** The baseline of a row, down from the page's top. */
const down = (k: number): number => 100 + 40 * k;

/** A form of four rows, each a label and a box 30 points wide and 16 high to its right, with what else its page prints. */
function form(name: string, more: readonly string[] = [], { labels = ROWS, filled = "" } = {}): string {
  const at = (k: number): string => `${7 + k} 0 R`;
  const all = ROWS.map((_, k) => at(k)).join(" ");
  return written(
    name,
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${all}] /DR << /Font << /F 5 0 R >> >> >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${all}] >>`,
      stream("", [words(72, 60, "What the store of the north quay holds, counted by hand and signed"), ...labels.map((l, k) => words(72, down(k), l)), ...more].join("\n")),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 30 16] /Resources << /Font << /F 5 0 R >> >>", `/Tx BMC BT /F 10 Tf 2 4 Td (${filled}) Tj ET EMC`),
      ...ROWS.map((row, k) => {
        const y = 792 - down(k) - 4;
        return `<< /Type /Ann#6Ft /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (${row}) /TU (${row}) /V (${filled}) /DA (/F 10 Tf 0 g) /Re#63t [140 ${y} 170 ${y + 16}] /F 4 /AP << /N 6 0 R >> >>`;
      }),
    ]),
  );
}

async function findings(now: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", form("Store, as it was.pdf")], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const beside = (k: number): string => words(176, down(k), String(12 + k));

it("names fields left blank beside which the answers are printed, from three on", async () => {
  expect(await findings(form("Store.pdf", [0, 1, 2].map(beside)))).toEqual([
    `- page 1: 3 fields are still blank, and what was put in stands on the page beside their boxes ("12" at "Buoys", "13" at "Ropes" and "14" at "Lamps"): who reads the form's fields finds nothing there, and anyone can still type in them. Write each into its field and take it off the page again, or take the fields out if nobody is to fill them in any more; leave what is a label or a hint for whoever fills them in.`,
  ]);
  expect(await findings(form("Store.pdf", [0, 1].map(beside)))).toEqual([]);
});

it("says nothing of hints set beside the boxes in grey", async () => {
  const hinted = (ink: string): string => form("Store.pdf", ["12", "a dozen", "with the spare one", "e.g. 14"].map((t, k) => `q ${ink} ${words(176, down(k), t)} Q`));
  expect(await findings(hinted("0.4 g"))).toEqual([]);
  expect(await findings(hinted("0 0 0.6 rg"))).toEqual([expect.stringContaining("4 fields are still blank")]);
});

it("counts those whose answer stands somewhat farther off, where others are answered so", async () => {
  const far = words(196, down(3), "15");
  expect(await findings(form("Store.pdf", [...[0, 1, 2].map(beside), far]))).toEqual([
    expect.stringContaining(`page 1: 4 fields are still blank, and what was put in stands on the page beside their boxes ("12" at "Buoys", "13" at "Ropes", "14" at "Lamps" and 1 more): `),
  ]);
  // One such word alone does not make its field an answered one.
  expect(await findings(form("Store.pdf", [far]))).toEqual([]);
});

it("names fields that share a label by their own names", async () => {
  expect(await findings(form("Store.pdf", [0, 1, 2].map(beside), { labels: ["Count", "Count", "Count", "Hooks"] }))).toEqual([expect.stringContaining(`("12" at "Buoys", "13" at "Ropes" and "14" at "Lamps")`)]);
});

it("names one field alone whose answer is printed over its box", async () => {
  expect(await findings(form("Store.pdf", [words(144, down(1), "13")]))).toEqual([
    `- page 1: a field is still blank, and what was put in stands on the page over its box ("13" at "Ropes"): who reads the form's field finds nothing there, and anyone can still type in it. Write it into the field and take it off the page again, or take the field out if nobody is to fill it in any more.`,
  ]);
});

it("says nothing of fields that were filled, or of labels in the place of others", async () => {
  expect(await findings(form("Store.pdf", [0, 1, 2, 3].map(beside), { filled: "9" }))).toEqual([]);
  // The longer label runs on into the box beside it.
  expect((await findings(form("Store.pdf", [], { labels: ["Red buoys at quay", "Ropes", "Lamps", "Hooks"] }))).filter((l) => l.includes("blank"))).toEqual([]);
});
