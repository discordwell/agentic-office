// A stamp: a line of text notes.md prints on a set of pages as part of each page, at a corner, an edge's middle or the
// centre, the same on each page or with a number that counts up a page. It is marked as a pagination artifact, as a
// header and footer tool marks one, keeps a quarter inch from the edge and 6 pt from the page's own text, and reads
// back as the line that makes it, so a later save changes or takes it out. A signature covers a page's content, so a
// signed file refuses a stamp and says a printed note keeps the signature.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

type Box = readonly [number, number, number, number];
const EDGE = 18;
const CLEAR = 6;

const HELVETICA =
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";

/** Pages of Letter, each drawing its own content stream with Helvetica as /F1; `page` adds keys to each page. */
function pages(contents: readonly string[], page = ""): Uint8Array {
  const n = contents.length;
  const kids = contents.map((_, k) => `${3 + k} 0 R`).join(" ");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${kids}] /Count ${n} >>`,
    ...contents.map(
      (_, k) =>
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${3 + n + k} 0 R /Resources << /Font << /F1 ${3 + 2 * n} 0 R >> >>${page} >>`,
    ),
    ...contents.map((c) => stream("", c)),
    HELVETICA,
  ]);
}

/** A page's body, and a reference printed at its foot on the right: "2026 0417" in 9 pt Helvetica at baseline 30. */
const body = (k: number): string =>
  [
    ...[700, 686, 672].map(
      (y) => `BT /F1 11 Tf 72 ${y} Td (Shipment record ${k}, line at ${y}.) Tj ET`,
    ),
    `BT /F1 9 Tf ${FOOT_X} 30 Td (2026 0417) Tj ET`,
  ].join("\n");
/** Helvetica's digits are 556 thousandths wide, its space 278; a digit reaches 19 below the baseline and 703 above. */
const FOOT_W = (8 * 556 + 278) * 0.009;
const FOOT_X = 612 - 72 - FOOT_W;
const FOOTER: Box = [FOOT_X, 30 - 0.019 * 9, FOOT_X + FOOT_W, 30 + 0.703 * 9];

function addLines(file: string, lines: readonly string[]): void {
  const path = join(`${file}.ao`, "notes.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
}

function editNotes(file: string, edit: (lines: string[]) => string[]): void {
  const path = join(`${file}.ao`, "notes.md");
  writeFileSync(path, `${edit(readFileSync(path, "utf8").trimEnd().split("\n")).join("\n")}\n`);
}

const stampLinesOf = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "notes.md"), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("stamp "));
const pageText = (file: string, n: number): string =>
  readFileSync(join(`${file}.ao`, "pages", `${String(n).padStart(2, "0")}.md`), "utf8");

/** Each pagination section ao wrote in the saved file: its marked-content properties, its /BBox and its text. */
function sections(file: string): { props: string; box: Box; text: string }[] {
  const bytes = readFileSync(file, "latin1");
  return [...bytes.matchAll(/\/Artifact <<([^>]*)>> BDC\n([^\n]*)\nEMC/gu)].map((m) => {
    const props = m[1] ?? "";
    const b = (/\/BBox \[([^\]]*)\]/u.exec(props)?.[1] ?? "").split(" ").map(Number);
    return {
      props,
      box: [b[0] ?? 0, b[1] ?? 0, b[2] ?? 0, b[3] ?? 0],
      text: /\((.*)\) Tj/u.exec(m[2] ?? "")?.[1] ?? "",
    };
  });
}

const gap = (a: Box, b: Box): number =>
  Math.hypot(Math.max(0, b[0] - a[2], a[0] - b[2]), Math.max(0, b[1] - a[3], a[1] - b[3]));
const fromEdge = (r: Box): number => Math.min(r[0], r[1], 612 - r[2], 792 - r[3]);

it("prints a numbered stamp on every page and a legend on some as part of each page, clear of the page's footer", async () => {
  const file = written("Shipments.pdf", pages([body(1), body(2), body(3)]));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const own = pageText(file, 3);
  addLines(file, [
    "stamp on all pages, bottom right, numbered: LFL-000041",
    "stamp on pages 2-3, bottom left: PRIVATE – FOR COUNSEL ONLY",
  ]);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(
    /a stamp printed at the bottom right of pages 1-3 at 10 pt, "LFL-000041" to "LFL-000043"/u,
  );
  const written_ = sections(file);
  expect(written_.map((s) => s.text).sort()).toEqual([
    "LFL-000041",
    "LFL-000042",
    "LFL-000043",
    "PRIVATE \\226 FOR COUNSEL ONLY",
    "PRIVATE \\226 FOR COUNSEL ONLY",
  ]);
  for (const s of written_) {
    expect(s.props).toMatch(/\/Type \/Pagination\b/u);
    expect({ text: s.text, edge: fromEdge(s.box) >= EDGE - 0.01 }).toEqual({
      text: s.text,
      edge: true,
    });
  }
  for (const s of written_.filter((x) => x.text.startsWith("LFL")))
    expect(gap(s.box, FOOTER)).toBeGreaterThanOrEqual(CLEAR - 0.25);
  // Part of the page, not a note over it.
  expect(readFileSync(file, "latin1")).not.toMatch(/\/Subtype\s*\/FreeText/u);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect(stampLinesOf(file)).toEqual([
    "stamp on all pages, bottom right, 10 pt, numbered: LFL-000041",
    "stamp on pages 2-3, bottom left, 10 pt: PRIVATE – FOR COUNSEL ONLY",
  ]);
  // The page's own text stays as it was: the stamp is its line of notes.md.
  expect(pageText(file, 3)).toBe(own);
});

it("takes a changed stamp's old text out of the file and prints the new one; a deleted line takes its stamp out", async () => {
  const file = written("Shipments.pdf", pages([body(1), body(2)]));
  await runAo(["open", file], {});
  addLines(file, [
    "stamp on all pages, top right, numbered: LFL-000041",
    "stamp on page 2, centre, 18 pt: VOID",
  ]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  editNotes(file, (lines) =>
    lines
      .filter((l) => !l.endsWith(": VOID"))
      .map((l) => (l.endsWith("LFL-000041") ? l.replace("LFL-000041", "LFL-000120") : l)),
  );
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).toContain("written whole");
  const bytes = readFileSync(file, "latin1");
  for (const gone of ["LFL-000041", "LFL-000042", "VOID"]) expect(bytes).not.toContain(gone);
  expect(stampLinesOf(file)).toEqual([
    "stamp on all pages, top right, 10 pt, numbered: LFL-000120",
  ]);
});

/**
 * Two pages with a page number another tool printed as a pagination artifact at the foot's middle, as a header and
 * footer tool writes one: its properties packed, its size set by the text matrix.
 */
const NUMBERED = pages(
  [1, 2].map((k) =>
    [
      `BT /F1 11 Tf 72 700 Td (Shipment record ${k}.) Tj ET`,
      "q",
      "/Artifact <</Attached [/Bottom]/Subtype /Footer/Type /Pagination>>BDC ",
      `BT 0 0 0 rg /F1 1 Tf 9 0 0 9 290 30 Tm (Folio ${k})Tj ET`,
      "EMC ",
      "Q",
    ].join("\n"),
  ),
);

/** A legend another tool drew in a form XObject, marked as a pagination watermark, in the page's middle. */
const WATERMARKED = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> /XObject << /Fm0 6 0 R >> >> >>",
  stream(
    "",
    "BT /F1 11 Tf 72 700 Td (Rates) Tj ET\nq /Artifact <</Subtype /Watermark /Type /Pagination>>BDC q 1 0 0 1 250 400 cm /Fm0 Do Q EMC Q",
  ),
  HELVETICA,
  stream(
    "/Type /XObject /Subtype /Form /BBox [0 0 200 50] /Resources << /Font << /F1 5 0 R >> >>",
    "BT /F1 24 Tf 0 10 Td (DRAFT) Tj ET",
  ),
]);

it("reads a legend another tool drew in a form XObject as its line", async () => {
  const file = written("Draft.pdf", WATERMARKED);
  await runAo(["open", file], {});
  expect(stampLinesOf(file)).toEqual(["stamp on page 1, centre, 24 pt: DRAFT"]);
});

it("reads another tool's pagination stamp as its line, keeps it through a save, and takes it out when its line goes", async () => {
  const file = written("Records.pdf", NUMBERED);
  await runAo(["open", file], {});
  expect(stampLinesOf(file)).toEqual([
    "stamp on all pages, bottom centre, 9 pt, numbered: Folio 1",
  ]);
  addLines(file, ['printed on page 1 "Shipment record 1.": Checked']);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(stampLinesOf(file)).toEqual([
    "stamp on all pages, bottom centre, 9 pt, numbered: Folio 1",
  ]);
  editNotes(file, (lines) => lines.filter((l) => !l.startsWith("stamp ")));
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(
    /the stamp "Folio 1" to "Folio 2" at the bottom centre of pages 1-2 taken out/u,
  );
  expect(stampLinesOf(file)).toEqual([]);
  expect(pageText(file, 2)).toContain("Shipment record 2.");
  expect(readFileSync(file, "latin1")).not.toContain("Folio");
});

it("sets a stamp at the corner a turned page shows, upright", async () => {
  const file = written("Turned.pdf", pages([body(1)], " /Rotate 90"));
  await runAo(["open", file], {});
  addLines(file, ["stamp on page 1, bottom right: LFL-000041"]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  await runAo(["open", file], {});
  // A stamp reads back only when its text runs left to right along a level line as the page is shown.
  expect(stampLinesOf(file)).toEqual(["stamp on page 1, bottom right, 10 pt: LFL-000041"]);
});

it("names a stamp nearer the page's drawings than 6 pt, and the nearest place clear of them", async () => {
  const banded = pages(["0.9 g 0 0 612 100 re f 0 g BT /F1 11 Tf 72 700 Td (Rates) Tj ET"]);
  const file = written("Banded.pdf", banded);
  await runAo(["open", file], {});
  addLines(file, ["stamp on page 1, bottom right: LFL-000041"]);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(
    /on page 1, it lies 0 pt from the page's own text or drawings: the nearest place that keeps a quarter inch from the edge and 6 pt from the page's text is [\d.]+ in (?:left|right|up|down)\b/u,
  );
});

/** One page signed by an approval signature, whose field holds the signature dictionary. */
const SIGNED = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /SigFlags 3 >> >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
  stream("", "BT /F1 11 Tf 72 700 Td (Shipment record 1.) Tj ET"),
  HELVETICA,
  "<< /FT /Sig /T (Approver) /V 7 0 R /Type /Annot /Subtype /Widget /Rect [0 0 0 0] /P 3 0 R /F 132 >>",
  "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Rowan Tide) /ByteRange [0 10 20 10] /Contents <00> >>",
]);

it("refuses a stamp on a signed file, leaves the file as it was, and offers printed notes, which keep the signature", async () => {
  const file = written("Signed.pdf", SIGNED);
  await runAo(["open", file], {});
  const before = readFileSync(file);
  addLines(file, ["stamp on page 1, bottom right: LFL-000041"]);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(1);
  expect(said.text).toMatch(
    /new stamp: a stamp is written into the pages' own content, which the approval signature by "Rowan Tide" covers, so it would break that signature/u,
  );
  expect(said.text).toContain("printed on page 3, 100% down: text");
  expect(readFileSync(file).equals(before)).toBe(true);
  expect(stampLinesOf(file)).toEqual(["stamp on page 1, bottom right: LFL-000041"]);
});
