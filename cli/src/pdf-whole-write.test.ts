// A save that changes a note on a file no signature covers writes the file whole, even after a revision another tool
// added, so the note's earlier text stays nowhere in it; the pages, the form's values, another's note, the bookmarks
// and the metadata read as they did.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const DEPOSIT = "The Guest will pay a deposit within 14 days.";

/** Two pages: a field with a value and a sentence on the first, another's note on the second; a bookmark, a title. */
function agreement(): Uint8Array {
  const bytes = pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /Outlines 9 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R 7 0 R] /Count 2 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream(
      "",
      `BT /F1 11 Tf 72 712 Td (Job title) Tj ET\nBT /F1 11 Tf 72 600 Td (${DEPOSIT}) Tj ET`,
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /FT /Tx /T (title) /V (Night porter) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [72 680 300 700] >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 8 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [11 0 R] >>",
    stream("", "BT /F1 11 Tf 72 712 Td (Second page) Tj ET"),
    "<< /Type /Outlines /First 10 0 R /Last 10 0 R /Count 1 >>",
    "<< /Title (Deposit terms) /Parent 9 0 R /Dest [3 0 R /XYZ 0 792 0] >>",
    "<< /Type /Annot /Subtype /Text /Rect [500 700 520 720] /Contents (Checked by Iris) /T (Iris) /P 7 0 R >>",
    "<< /Title (Room booking) /Author (Ottilie Penn) >>",
  ]);
  const text = Buffer.from(bytes)
    .toString("latin1")
    .replace("/Root 1 0 R >>", "/Root 1 0 R /Info 12 0 R >>");
  return new Uint8Array(Buffer.from(text, "latin1"));
}

/** Another tool's revision after ao's: /Info written again, with a producer. */
function otherToolsRevision(file: string): void {
  const text = readFileSync(file, "latin1");
  const prev = [...text.matchAll(/startxref\s+(\d+)/gu)].at(-1)?.[1] ?? "0";
  const size = [...text.matchAll(/\/Size\s+(\d+)/gu)].at(-1)?.[1] ?? "13";
  const body =
    "\n12 0 obj\n<< /Title (Room booking) /Author (Ottilie Penn) /Producer (Other tool) >>\nendobj\n";
  const at = text.length + 1;
  const table = `xref\n0 1\n0000000000 65535 f\r\n12 1\n${String(at).padStart(10, "0")} 00000 n\r\n`;
  const trailer = `trailer\n<< /Size ${size} /Root 1 0 R /Info 12 0 R /Prev ${prev} >>\nstartxref\n${text.length + body.length}\n%%EOF\n`;
  writeFileSync(file, Buffer.from(text + body + table + trailer, "latin1"));
}

/** What a reader of the file sees that the save did not touch, read from its latest objects. */
function untouched(file: string) {
  const text = readFileSync(file, "latin1");
  const objects = new Map<number, string>();
  for (const m of text.matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  const all = [...objects.values()];
  const data = (n: number): string =>
    /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(objects.get(n) ?? "")?.[1] ?? "";
  const holds = (re: RegExp): number => all.filter((b) => re.test(b)).length;
  return {
    pages: [data(4), data(8)],
    value: holds(
      /\/T\s*\(title\)[\s\S]*\/V\s*\(Night porter\)|\/V\s*\(Night porter\)[\s\S]*\/T\s*\(title\)/u,
    ),
    others: holds(/\/Contents\s*\(Checked by Iris\)/u),
    bookmark: holds(/\/Title\s*\(Deposit terms\)/u),
    metadata: holds(/\/Producer\s*\(Other tool\)/u),
  };
}

it("writes the file whole when a save changes a note after another tool's revision, keeping what it did not touch", async () => {
  const file = written("Booking.pdf", agreement());
  const pages = untouched(file).pages;
  await runAo(["open", file], {});
  const notes = join(`${file}.ao`, "notes.md");
  writeFileSync(
    notes,
    `${readFileSync(notes, "utf8")}on page 1 "${DEPOSIT}": 18 June 2027: pay the deposit.\n`,
  );
  expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
  otherToolsRevision(file);
  const before = untouched(file);

  await runAo(["open", file], {});
  writeFileSync(notes, readFileSync(notes, "utf8").replace("18 June 2027", "25 June 2027"));
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).toContain("with the file written whole");
  const now = readFileSync(file, "latin1");
  expect(now.match(/startxref/gu)?.length).toBe(1);
  expect(now).not.toContain("18 June 2027");
  expect(now).toContain("25 June 2027");
  expect(untouched(file)).toEqual(before);
  expect(before).toEqual({ pages, value: 1, others: 1, bookmark: 1, metadata: 1 });
});
