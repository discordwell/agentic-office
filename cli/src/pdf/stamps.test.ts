import { texts } from "@agentic-office/calls/pdf/testing/calls";
import { pdf, type Page } from "@agentic-office/calls/pdf/testing/pdf";
import { expect, test } from "vitest";
import { objectWith, opened, saved, type Folder } from "./testing/folder.ts";

const page = (k: number, more: Partial<Page> = {}): Page => ({ text: [{ at: [72, 100], words: `Shipment record ${k}` }, { at: [490, 812], words: "2026 0417", size: 9 }], ...more });
/** A line at the head and the number at the foot of a page, as a tool that prints them marks them. */
const headed = (k: number): Page =>
  page(k, { drawn: `/Artifact <</Attached [/Top] /Subtype /Header /Type /Pagination>> BDC\nq 1 0 0 1 72 806 cm BT /F1 9 Tf 0 0 Td (Ledger Review) Tj ET Q\nEMC\n/Artifact <</Attached [/Bottom]/Subtype /Footer/Type /Pagination>>BDC \nBT 0 0 0 rg /F1 1 Tf 9 0 0 9 290 30 Tm (Folio ${k})Tj ET\nEMC ` });
const lines = (f: Folder): string[] => f.text("notes.md").split("\n").filter((l) => l.startsWith("stamp "));
/** The stamps ao printed: their words, and their boxes from the foot of the page. */
const printed = ({ bytes }: Folder): [string, ...number[]][] =>
  [...Buffer.from(bytes).toString("latin1").matchAll(/\/Artifact <<([^>]*AO[^>]*|[^>]*\/BBox[^>]*)>> BDC\n([\s\S]*?)\nEMC/gu)].map((m) => [/\(([^)]*)\) Tj/u.exec(m[2] ?? "")?.[1] ?? "", ...(/\/BBox \[([^\]]*)\]/u.exec(m[1] ?? "")?.[1] ?? "").split(" ").map(Number)]);

const LFL = "stamp on all pages, bottom right, numbered: LFL-000041";

test("a stamp is printed as part of each page it names, its number counted up, half an inch from the foot, clear of what the page has there", async () => {
  const s = await saved(await opened(pdf([page(1), page(2), page(3)])), { notes: [LFL, "stamp on pages 2-3, bottom left: PRIVATE"] });
  expect(printed(s).map(([words, ...box]) => [words, ...box.map(Math.round)])).toEqual([["LFL-000041", 478, 43, 532, 52], ["LFL-000042", 478, 43, 532, 52], ["PRIVATE", 73, 36, 115, 45], ["LFL-000043", 478, 43, 532, 52], ["PRIVATE", 73, 36, 115, 45]]);
  expect([lines(s), await texts(s.bytes)]).toEqual([["stamp on all pages, bottom right, 10 pt, numbered: LFL-000041", "stamp on pages 2-3, bottom left, 10 pt: PRIVATE"], ["Shipment record 1", "2026 0417", "Shipment record 2", "2026 0417", "Shipment record 3", "2026 0417"]]);
  expect(s.said).toContain('a stamp printed at the bottom right of pages 1-3 at 10 pt, "LFL-000041" to "LFL-000043"');
});

test("a stamp is worded otherwise by its line and goes with it, and nothing of the old one stays in the file", async () => {
  const first = await saved(await opened(pdf([page(1), page(2)])), { notes: [LFL, "stamp on page 2, centre, 18 pt: VOID"] });
  const s = await saved(first, { notes: (t) => t.replace("LFL-000041", "LFL-000120").replace(/.*: VOID\n/u, "") });
  expect([printed(s).map(([words]) => words), lines(s), ["LFL-00004", "VOID"].filter((w) => Buffer.from(s.bytes).includes(w))]).toEqual([["LFL-000120", "LFL-000121"], ["stamp on all pages, bottom right, 10 pt, numbered: LFL-000120"], []]);
});

test("what another tool printed on the pages has its line too: it stays while the line does, is worded otherwise in its own place, size and typeface, and goes from the pages the line no longer names", async () => {
  const f = await opened(pdf([headed(1), headed(2)]));
  expect(lines(f)).toEqual(["stamp on all pages, top left, 9 pt: Ledger Review", "stamp on all pages, bottom centre, 9 pt, numbered: Folio 1"]);
  const s = await saved(f, { notes: (t) => `${t.replace("Ledger Review", "Ledger Audit")}on page 1 "Shipment": Checked.\n` });
  expect([objectWith(s.bytes, "Ledger Audit"), lines(s).length]).toEqual([expect.stringContaining("BT /F1 9 Tf 0 g 1 0 0 1 72 806 Tm (Ledger Audit) Tj ET"), 2]);
  const less = await saved(s, { notes: (t) => t.replace(/stamp .*Folio.*\n/u, "").replace("stamp on all pages, top left", "stamp on page 1, top left") });
  expect([lines(less), Buffer.from(less.bytes).includes("Folio"), (await texts(less.bytes)).length]).toEqual([["stamp on page 1, top left, 9 pt: Ledger Audit"], false, 4]);
  expect(less.said).toContain('the stamp "Folio 1" to "Folio 2" at the bottom centre of pages 1-2 taken out');
});

test("a stamp is upright at the corner a turned page shows, and as large as asked on a page whose content leaves its drawing scaled or a mark open", async () => {
  const s = await saved(await opened(pdf([page(1, { keys: "/Rotate 90" }), page(2, { drawn: "2 0 0 2 0 0 cm q /P <</MCID 0>> BDC" })])), { notes: ["stamp on all pages, bottom right: LFL-1"] });
  // Its line says the same corner and size for both pages, as a viewer shows them.
  expect(lines(s)).toEqual(["stamp on all pages, bottom right, 10 pt: LFL-1"]);
});

test("a stamp that lies on a drawing of the page is printed and told with the nearest free place", async () => {
  const s = await saved(await opened(pdf([page(1, { drawn: "0.9 g 0 0 595 100 re f 0 g" })])), { notes: ["stamp on page 1, bottom right: LFL-1"] });
  expect([s.said, lines(s).length]).toEqual([expect.stringMatching(/it lies 0 pt from the page's own text or drawings: the nearest place .* is [\d.]+ in left and [\d.]+ in up/u), 1]);
});

const SIGNED = pdf([{ ...page(1), on: [{ box: [0, 0, 0, 0], keys: "/Subtype /Widget /FT /Sig /T (Approver) /V {o0} /F 132" }] }], {
  objects: ["<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Rowan Tide) /ByteRange [0 10 20 10] /Contents <00> >>"],
});
test("no stamp of a save is printed where one cannot be: on a signed file, on a page that ends a state it never began, with a letter its typeface lacks, with no number to count or no page, and its line is told", async () => {
  const cases: [string, Uint8Array, string, RegExp][] = [
    ["on a file that is signed", SIGNED, "stamp on page 1, top left: A-2", /the approval signature by "Rowan Tide" covers.*printed on page/su],
    ["on a page whose content ends a state it never began", pdf([page(1), page(2, { drawn: "2 0 0 2 0 0 cm Q" })]), "stamp on page 2, top left: A-2", /page 2's content restores a graphics state it never saved/u],
    ["with a letter its typeface lacks", pdf([page(1)]), "stamp on page 1, top left: 東京", /holds "東", "京", which a stamp's font, Helvetica, cannot draw/u],
    ["that is numbered with no number", pdf([page(1)]), "stamp on page 1, top left, numbered: Exhibit A", /does not end with a number/u],
    ["on pages the file has not", pdf([page(1)]), "stamp on pages 3-1, top left: A-2", /run backwards/u],
  ];
  for (const [what, bytes, line, why] of cases) {
    const s = await saved(await opened(bytes), { notes: ["stamp on page 1, bottom right: LFL-1", line] });
    expect([what, s.said, Buffer.from(s.bytes).equals(bytes), lines(s)]).toEqual([what, expect.stringMatching(why), true, ["stamp on page 1, bottom right: LFL-1", line]]);
  }
});
