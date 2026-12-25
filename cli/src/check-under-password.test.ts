// ao check on files that open only with a password: one that was given a password is not told to be mended, and one that
// lost it is named, as whoever it is sent to can open it.
import { afterEach, expect, it } from "vitest";
import { docxStarter, pptxStarter, xlsxStarter } from "@agentic-office/service/core";
import { isTold } from "@agentic-office/service/ao/check";
import { compoundFile } from "../../engine/service/src/core/opc/packages.fixture.ts";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lockedPdf } from "./testing/locked-pdf.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const PAGE = [
  "<< /Type /Catalog /Pages 2 0 R >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
  stream("", "BT /F1 11 Tf 72 700 Td (Pay from 1 July 2027: 2,140.00 a month.) Tj ET"),
  "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
];
const LOCKED = compoundFile(["EncryptionInfo", "EncryptedPackage"]);
const KINDS = [
  ["docx", "Word", docxStarter("letter").slice(), LOCKED],
  ["xlsx", "Excel", xlsxStarter(), LOCKED],
  ["pptx", "PowerPoint", pptxStarter(), LOCKED],
  ["pdf", "a PDF reader", pdfBytes(PAGE), lockedPdf(PAGE, "let me in")],
] as const;
const GONE = "- the file: it opens for anybody now, and as it was only with a password. Set the password on it again, or say in your reply that it has none any more.";

async function findings(kind: string, now: Uint8Array, old: Uint8Array | null = null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written(`Pay, as it was.${kind}`, old)];
  const { text } = await runAo(["check", written(`Pay.${kind}`, now), ...against], { PATH: "" });
  expect(text).not.toContain("Not checked");
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it.each(KINDS)("ao check says of a .%s under a password that it was not checked, and not to mend it", async (kind, program, open, locked) => {
  const said = [expect.stringMatching(new RegExp(`^- the file: nothing in it was checked, as ao does not read it: it .*password.*\\. Open it in ${program} and look yourself, or check a copy saved without the password\\.$`, "u"))];
  expect(await findings(kind, locked)).toEqual(said);
  expect(await findings(kind, locked, open)).toEqual(said);
});

it.each(KINDS)("ao check names a password that a .%s lost", async (kind, _, open, locked) => {
  expect(await findings(kind, open)).not.toContain(GONE);
  expect(await findings(kind, open, open)).not.toContain(GONE);
  expect(await findings(kind, open, locked)).toContain(GONE);
});

it("says nothing of it to who told the person", () => {
  const key = "password gone";
  for (const reply of ["I took the password off, as you asked.", "Pay.xlsx is saved unlocked."]) expect(isTold({ key }, reply), reply).toBe(true);
  expect(isTold({ key }, "The July pay is in row 9.")).toBe(false);
});
