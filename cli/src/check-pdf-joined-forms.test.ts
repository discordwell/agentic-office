// ao check on filled forms joined into one PDF. Fields of one name are one field by the format, so a program that reads
// the joined form finds one person's answers for all; and where the form lists the first one's fields alone, it finds
// none of the others'.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

interface Sheet {
  readonly name: string;
  readonly boat: string;
  /** What stands before the names of its fields. */
  readonly top?: string;
}

/** The forms of several people, a page each, with the fields of the first `listed` in the file's form. */
function joined(sheets: readonly Sheet[], listed = sheets.length): Uint8Array {
  const FIRST = 4;
  const PER = 6;
  const at = (k: number, i: number): string => `${FIRST + PER * k + i} 0 R`;
  const refs = (k: number): string => `${at(k, 2)} ${at(k, 4)}`;
  const box = (k: number, label: string, value: string, top: string, y: number, look: string): string =>
    `<< /Sub#74ype /Widget /P ${at(k, 0)} /FT /Tx /T (${top}${label.toLowerCase()}) /TU (${label}) /V (${value}) /DA (/Helv 11 Tf 0 g) /F 4 /Re#63t [140 ${y - 6} 400 ${y + 12}] /AP << /N ${look} >> >>`;
  const look = (value: string): string => stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 260 18] /Resources << /Font << /Helv 3 0 R >> >>", `/Tx BMC q BT /Helv 11 Tf 2 5 Td (${value}) Tj ET Q EMC`);
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${sheets.slice(0, listed).map((_, k) => refs(k)).join(" ")}] /DR << /Font << /Helv 3 0 R >> >> >> >>`,
    `<< /Type /Pages /Kids [${sheets.map((_, k) => at(k, 0)).join(" ")}] /Count ${sheets.length} >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...sheets.flatMap(({ name, boat, top = "" }, k) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${at(k, 1)} /Resources << /Font << /F1 3 0 R >> >> /An#6eots [${refs(k)}] >>`,
      stream("", "BT /F1 11 Tf 72 700 Td (Name) Tj 0 -30 Td (Boat) Tj ET"),
      box(k, "Name", name, top, 700, at(k, 3)),
      look(name),
      box(k, "Boat", boat, top, 670, at(k, 5)),
      look(boat),
    ]),
  ]);
}

async function findings(now: Uint8Array, old?: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Berths.pdf", now), ...(old === undefined ? [] : ["--against", written("Berths, before.pdf", old)])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const [ONE, TWO] = [{ name: "Tilda Wren", boat: "Razorbill" }, { name: "Osric Penn", boat: "Little Auk" }] as const;
const MEND = `Join the forms anew, each with a name of its own before its fields' (pypdf: r = PdfReader(path); r.add_form_topname("form2"); writer.append(r)).`;

it("names the fields that several joined forms answer under one name", async () => {
  const line = `- the form: 2 fields stand in it more than once under one name with different answers, as joined forms do: "Name" is "Tilda Wren" on page 1 and "Osric Penn" on page 2. Fields of one name are one field, so a program that reads the form finds one of the answers for all. ${MEND}`;
  expect(await findings(joined([ONE, TWO]))).toEqual([line]);
  expect(await findings(joined([ONE, TWO]), joined([ONE]))).toEqual([line]);
});

it("names the answers that the form of the joined file does not list", async () => {
  expect(await findings(joined([ONE, TWO], 1))).toEqual([
    `- the form: 2 answers stand in boxes that the file's form does not list ("Osric Penn" and "Little Auk", on page 2), as joined forms do where the first one's fields alone are listed: a program that reads the form does not find them. ${MEND}`,
  ]);
});

it("says nothing where each has names of its own, the answers are the same, or the file was so before", async () => {
  expect(await findings(joined([ONE, { ...TWO, top: "second " }]))).toEqual([]);
  expect(await findings(joined([ONE, ONE]))).toEqual([]);
  expect(await findings(joined([ONE, TWO]), joined([ONE, TWO]))).toEqual([]);
});
