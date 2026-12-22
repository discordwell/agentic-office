// ao check and ao look on a PDF locked against changes: one that opens for everybody is checked and drawn as any other,
// one that asks for a password is said to be unchecked, and neither is told to be written again.
import { existsSync, readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lockedPdf } from "./testing/locked-pdf.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** An agreement of a page: its lines of text, each at a height, and a field that holds a name. */
const agreement = (lines: readonly (readonly [number, string])[], look = "/AP << /N 7 0 R >>"): string[] => [
  "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/F1 11 Tf 0 g) /DR << /Font << /F1 5 0 R >> >> >> >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [6 0 R] /Resources << /Font << /F1 5 0 R >> >> >>",
  stream("", lines.map(([y, text]) => `BT /F1 11 Tf 72 ${y} Td (${text}) Tj ET`).join("\n")),
  "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (renter) /TU (Renter) /V (Nils Aldous) /DA (/F1 11 Tf 0 g) /F 4 /Re#63t [72 500 300 518] ${look} >>`,
  stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 228 18] /Resources << /Font << /F1 5 0 R >> >>", "/Tx BMC BT /F1 11 Tf 2 5 Td (Nils Aldous) Tj ET EMC"),
];
const WELL = [[700, "The boathouse is let from 1 July 2027."], [680, "The rent is 640.00 a month."]] as const;
const OVER = [...WELL, [681, "The rent is 655.00 a month."]] as const;

async function check(now: Uint8Array, old: Uint8Array | null = null): Promise<{ readonly text: string; readonly path: string }> {
  const path = written("Agreement.pdf", now);
  const against = old === null ? [] : ["--against", written("Agreement, as it was.pdf", old)];
  return { text: (await runAo(["check", path, ...against], { PATH: "" })).text, path };
}
const findings = async (now: Uint8Array, old: Uint8Array | null = null): Promise<string[]> => (await check(now, old)).text.split("\n").filter((l) => l.startsWith("- "));

describe("ao check on a PDF locked against changes", () => {
  it("says of one that opens without a password what it says of the same file with no lock", async () => {
    for (const faulty of [agreement(OVER), agreement(WELL, "")]) {
      const said = await findings(pdfBytes(faulty), pdfBytes(agreement(WELL)));
      expect(said).toHaveLength(1);
      expect(await findings(lockedPdf(faulty), pdfBytes(agreement(WELL)))).toEqual(said);
      expect(await findings(lockedPdf(faulty), lockedPdf(agreement(WELL)))).toEqual(said);
      expect(await findings(lockedPdf(faulty))).toEqual(await findings(pdfBytes(faulty)));
    }
  });

  it("finds nothing to mend in a sound one, and leaves its lock on it", async () => {
    const file = lockedPdf(agreement(WELL));
    const { text, path } = await check(file, pdfBytes(agreement(WELL)));
    expect(text).toContain("nothing to mend found");
    expect(new Uint8Array(readFileSync(path))).toEqual(file);
    expect(await findings(pdfBytes(agreement(WELL)), file)).toEqual([]);
  });

  it("draws one that opens without a password, and leaves its lock on it", async () => {
    const file = lockedPdf(agreement(WELL));
    const path = written("Agreement.pdf", file);
    const { exit, text } = await runAo(["look", path], { PATH: "" });
    expect(exit).toBe(0);
    expect(text).toContain("page 1: The boathouse is let from 1 July 2027.");
    expect(existsSync(`${path}.pages/page-01.png`)).toBe(true);
    expect(new Uint8Array(readFileSync(path))).toEqual(file);
    expect((await runAo(["look", written("Agreement.pdf", lockedPdf(agreement(WELL), "let me in"))], { PATH: "" })).text).toContain("cannot be drawn: it is encrypted, with a password");
  });

  it("says of one that asks for a password that nothing in it was checked", async () => {
    expect(await findings(lockedPdf(agreement(WELL), "let me in"))).toEqual([
      "- the file: nothing in it was checked, as ao does not read it: it is encrypted, with a password or in a way ao does not read. Open it in a PDF reader and look yourself, or check a copy saved without the password.",
    ]);
  });
});
