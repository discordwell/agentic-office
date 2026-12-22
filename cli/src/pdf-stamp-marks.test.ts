// Stamps another tool drew, as the folder lists them: a line changed keeps the stamp's place, size and font where that
// font holds the new text, and says which font it used where it does not; a save prints its stamps whole or not at
// all; a line left as it was is never checked as a new stamp, so a mark ao would not draw stays and its line can still
// be deleted; and every refused line says why and what to write instead.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import {
  addLines,
  editNotes,
  HELVETICA,
  pages,
  sections,
  stampLinesOf,
} from "./testing/stamp-pages.ts";

afterEach(removeCopies);

/** A page with a header and a footer as a header and footer tool writes them: pagination artifacts in Helvetica. */
const headed = (n: number, of: number): string =>
  [
    "/Artifact <</Attached [/Top] /Subtype /Header /Type /Pagination>> BDC",
    "q 1 0 0 1 72 756 cm BT /F1 9 Tf 0 0 Td (Northwind Ledger Review) Tj ET Q",
    "EMC",
    `BT /F1 12 Tf 72 700 Td (Ledger page ${n}, its first line.) Tj ET`,
    "/Artifact <</Attached [/Bottom] /Subtype /Footer /Type /Pagination>> BDC",
    `BT /F1 9 Tf 280 30 Td (Sheet ${n} of ${of}) Tj ET`,
    "EMC",
  ].join("\n");
const HEADED = pages([headed(1, 2), headed(2, 2)]);
const HEADER = "q 1 0 0 1 72 756 cm BT /F1 9 Tf 0 0 Td (Northwind Ledger Review) Tj ET Q";

const save = async (file: string) => runAo(["save", file], {});

it("changes another tool's header in its own place, size and font", async () => {
  const file = written("Ledger.pdf", HEADED);
  await runAo(["open", file], {});
  editNotes(file, (lines) =>
    lines.map((l) => l.replace(": Northwind Ledger Review", ": Northwind Ledger Audit")),
  );
  const said = await save(file);
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(
    /the stamp at the top left of pages 1-2 now reads "Northwind Ledger Audit", at 9 pt in its own place, in its own font, Helvetica/u,
  );
  const drawn = sections(file).filter((s) => s.text === "Northwind Ledger Audit");
  expect(
    drawn.map((s) =>
      /^BT (\/\w+ [\d.]+) Tf 0 g 1 0 0 1 ([\d.]+ [\d.]+) Tm/u.exec(s.line)?.slice(1),
    ),
  ).toEqual([
    ["/F1 9", "72 756"],
    ["/F1 9", "72 756"],
  ]);
  await runAo(["open", file], {});
  expect(stampLinesOf(file)).toContain(
    "stamp on all pages, top left, 9 pt: Northwind Ledger Audit",
  );
});

it("takes another tool's header off the pages its line no longer names and leaves it as it was on the others", async () => {
  const file = written("Ledger.pdf", HEADED);
  await runAo(["open", file], {});
  editNotes(file, (lines) =>
    lines.map((l) =>
      l.replace("stamp on all pages, top left, 9 pt:", "stamp on page 1, top left, 9 pt:"),
    ),
  );
  const said = await save(file);
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(
    /the stamp "Northwind Ledger Review" at the top left of page 2 taken out/u,
  );
  expect(said.text).not.toMatch(/still reads it|top left of page 1\b/u);
  // Page 1 draws its header from its own stream, as the other tool wrote it.
  expect(readFileSync(file, "latin1").split(HEADER)).toHaveLength(2);
});

/** A page footer in a font another tool subset to the characters of "Folio 1". */
const FOLIO = (() => {
  const held = new Set("Folio 1");
  const widths = Array.from({ length: 91 }, (_, k) =>
    held.has(String.fromCharCode(32 + k)) ? 500 : 0,
  );
  return pages(
    [
      "/Artifact <</Type /Pagination /Subtype /Footer>> BDC BT /F1 10 Tf 280 30 Td (Folio 1) Tj ET EMC",
    ],
    "",
    `<< /Type /Font /Subtype /Type1 /BaseFont /KQZWVX+Ledger /FirstChar 32 /LastChar 122 /Widths [${widths.join(" ")}] /Encoding /WinAnsiEncoding >>`,
  );
})();

it("says it printed a changed stamp in Helvetica where the stamp's own font lacks the new text", async () => {
  const file = written("Folio.pdf", FOLIO);
  await runAo(["open", file], {});
  expect(stampLinesOf(file)).toEqual(["stamp on page 1, bottom centre, 10 pt: Folio 1"]);
  editNotes(file, (lines) => lines.map((l) => l.replace(": Folio 1", ": Folio 9")));
  const said = await save(file);
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(
    /now reads "Folio 9", at 10 pt in its own place, in Helvetica, since its own font, KQZWVX\+Ledger, lacks the new text/u,
  );
});

it("writes no stamp of a save when one of its stamp lines is refused, and says the file was not written", async () => {
  const file = written("Ledger.pdf", HEADED);
  await runAo(["open", file], {});
  const before = readFileSync(file);
  editNotes(file, (lines) =>
    lines.map((l) => l.replace(": Northwind Ledger Review", ": Northwind Ledger Review 🙂")),
  );
  addLines(file, ["stamp on all pages, bottom right, numbered: NW-001"]);
  const said = await save(file);
  expect(said.exit).toBe(1);
  expect(said.text).toMatch(
    /^Not saved: no line of Ledger\.pdf's folder could be written, and the file is as it was\./u,
  );
  expect(said.text).toMatch(
    /new stamp: its text holds "🙂", which a stamp's font, Helvetica, cannot draw/u,
  );
  expect(said.text).toMatch(
    /new stamp: not written: a save prints its stamps together or not at all, and line \d+ was refused/u,
  );
  expect(readFileSync(file).equals(before)).toBe(true);
});

/** A watermark at 80 pt and a reference at 3 pt, each a one-line pagination artifact another tool drew. */
const MARKED = pages([
  [
    "BT /F1 12 Tf 72 700 Td (Quarterly figures, first line.) Tj ET",
    "/Artifact <</Type /Pagination /Subtype /Watermark>> BDC",
    "0.8 g BT /F1 80 Tf 150 300 Td (PROOF) Tj ET",
    "EMC",
    "/Artifact <</Type /Pagination /Subtype /Footer>> BDC",
    "BT /F1 3 Tf 520 20 Td (R-0001) Tj ET",
    "EMC",
  ].join("\n"),
]);

it("keeps another tool's marks ao would not draw through a save, and takes one out when its line goes", async () => {
  const file = written("Figures.pdf", MARKED);
  await runAo(["open", file], {});
  const listed = stampLinesOf(file);
  expect(listed.map((l) => /, ([\d.]+) pt:/u.exec(l)?.[1])).toEqual(["80", "3"]);
  const idle = await save(file);
  expect([idle.exit, idle.text.split("\n")[0]]).toEqual([
    0,
    "Nothing to save: no line of fields.md or notes.md differs from Figures.pdf.",
  ]);
  addLines(file, ['on page 1 "Quarterly figures": Checked against the ledger']);
  expect((await save(file)).exit).toBe(0);
  expect(stampLinesOf(file)).toEqual(listed);
  editNotes(file, (lines) => lines.filter((l) => !l.endsWith(": PROOF")));
  expect((await save(file)).exit).toBe(0);
  await runAo(["open", file], {});
  expect(stampLinesOf(file)).toEqual([listed[1]]);
});

const PLAIN = pages([1, 2, 3].map((k) => `BT /F1 12 Tf 72 700 Td (Inventory page ${k}.) Tj ET`));

/** One page that declares PDF/A-2B in its XMP metadata. */
const ARCHIVAL = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R /Metadata 6 0 R >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
  stream("", "BT /F1 12 Tf 72 700 Td (Inventory page 1.) Tj ET"),
  HELVETICA,
  stream(
    "/Type /Metadata /Subtype /XML",
    '<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" pdfaid:part="2" pdfaid:conformance="B"/></rdf:RDF></x:xmpmeta><?xpacket end="w"?>',
  ),
]);

it.each([
  [
    PLAIN,
    "stamp on page 1, bottom right: 東京 OFFICE",
    /its text holds "東", "京", which a stamp's font, Helvetica, cannot draw: write the text without them, or a new line of the page's file in pages\/, printed in a font that has them, instead/u,
  ],
  [
    PLAIN,
    "stamp on page 1, bottom right: Filed 🙂",
    /its text holds "🙂", which a stamp's font, Helvetica, cannot draw/u,
  ],
  [
    PLAIN,
    "stamp on all pages, bottom right, numbered: Exhibit A",
    /it is numbered, and its text does not end with a number: write a text that ends with the first page's number/u,
  ],
  [
    PLAIN,
    "stamp on pages 3-1, bottom right: KV",
    /its pages, "3-1", run backwards: write all pages, or pages from 1 to 3 instead \(did you mean 1-3\?\)/u,
  ],
  [
    PLAIN,
    "stamp on pages 2-5, bottom right: KV",
    /its pages, "2-5", go past the file's last page, 3/u,
  ],
  [PLAIN, "stamp on page 0, bottom right: KV", /its pages, "0", are not page numbers from 1 to 3/u],
  [
    ARCHIVAL,
    "stamp on page 1, bottom right: KV",
    /the file declares PDF\/A-2B, which needs every font in it embedded/u,
  ],
  [
    ARCHIVAL,
    'printed on page 1 "Inventory page 1.": Counted',
    /the file declares PDF\/A-2B, which requires every font in it embedded, and a printed note's font is not: write/u,
  ],
])("says why it refuses a line and what to write instead: %#", async (bytes, line, why) => {
  const file = written("Inventory.pdf", bytes);
  await runAo(["open", file], {});
  addLines(file, [line]);
  const said = await save(file);
  expect(said.exit).toBe(1);
  expect(said.text).toMatch(why);
  expect(said.text).not.toMatch(/problems? with the input/u);
});
