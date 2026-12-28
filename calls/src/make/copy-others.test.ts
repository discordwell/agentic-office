// make, a copy to send of a workbook, a deck and a PDF: what goes, what stays as something that shows needs it, and that
// the bytes no longer hold what the answer says is out.
import { openPackage, DEFAULT_LIMITS, packageParts, unreadPart } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { change, make, read, type CleanCopy, type MadeCopy } from "../index.ts";
import { latin1 } from "../pdf/testing/calls.ts";
import { pdf } from "../pdf/testing/pdf.ts";
import { book, partsOf } from "../testing/book.ts";
import { deckOf, harbour, partsOf as deckParts, textBox, title } from "../testing/deck.ts";
import { over, related } from "../testing/over.ts";

const NOW = new Date("2027-03-02T09:00:00Z");
const BY = { author: "Tove Berg", now: NOW };
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
async function copied(of: Uint8Array, more: Partial<CleanCopy> = {}): Promise<MadeCopy> {
  const r = await make({ as: "copy", of, changes: "accept", now: NOW, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "pdf") expect(unreadPart(of, r.file)).toBeNull();
  return r;
}
const lines = async (file: Uint8Array): Promise<string[]> => {
  const r = await read(file);
  return r.ok ? r.lines.map((l) => l.text) : [];
};
const names = (made: readonly { readonly kind: string }[]): string[] => made.map((h) => ("what" in h ? `${h.kind} ${String(h.what)}` : h.kind));

test("a workbook goes without hidden sheets, rows and columns that nothing else reads, and says which stay as a sum has them", async () => {
  const file = book([
    { name: "Fees", rows: [["Boat", "Fee", "Cost"], ["Gig", 27, 20], ["Yawl", 40, 31], ["Sum", { f: "SUM(B2:B3)", v: 67 }]], before: '<cols><col min="3" max="3" width="9" hidden="1" customWidth="1"/></cols>' },
    { name: "Old fees", rows: [["Gig", 25]], state: "hidden" },
    { name: "Rates", rows: [["Gig", { f: "Base!A1*2", v: 54 }], ["Skiff", 12]] },
    { name: "Base", rows: [[27]], state: "hidden" },
  ]);
  const hidden = over(file, { "/xl/worksheets/sheet1.xml": (xml) => xml.replace('<row r="3">', '<row r="3" hidden="1">'), "/xl/worksheets/sheet3.xml": (xml) => xml.replace('<row r="2">', '<row r="2" hidden="1">') });
  const made = await copied(hidden);
  expect(made.took.flatMap((h) => (h.kind === "hidden" ? [[h.what, h.lines[0]]] : []))).toEqual([["columns", "Fees!C:C"], ["sheet", "Old fees"], ["rows", "Rates!2:2"]]);
  expect(made.left.flatMap((h) => (h.kind === "hidden" ? [[h.what, h.lines[0]]] : []))).toEqual([["rows", "Fees!3:3"], ["sheet", "Base"]]);
  expect((await lines(made.file)).filter((t) => /^[A-Z]1: /u.test(t))).toEqual(["A1: Boat", "B1: Fee", "A1: Gig", "B1: =Base!A1*2 → 54", "A1: 27"]);
});

test("a workbook's notes go with their boxes, and so do words that only its stores hold", async () => {
  const noted = await change(book([{ name: "Crew", rows: [["Name"], ["Ann Lark"]] }]), [{ cell: "Crew!A2", comment: "Since May?" }], BY);
  if (!noted.ok) throw new Error(noted.refused[0]?.said);
  const file = over(noted.file, {
    "/xl/worksheets/sheet1.xml": (xml) => xml.replace(/<c r="A2"[^>]*>.*?<\/c>/u, '<c r="A2" t="s"><v>1</v></c>'),
    "/xl/sharedStrings.xml": `<sst ${MAIN} count="1" uniqueCount="2"><si><t>Karl Wren</t></si><si><t>Ann Lark</t></si></sst>`,
  });
  const made = await copied(file);
  const parts = partsOf(made.file);
  expect(names(made.took)).toEqual(["comment", "left_in_file"]);
  expect(made.left).toEqual([]);
  expect([...parts.keys()].filter((n) => /comment|vml|person/iu.test(n))).toEqual([]);
  expect([...parts.values()].join("")).not.toMatch(/Karl Wren|Since May|legacyDrawing/u);
  expect(await lines(made.file)).toEqual((await lines(file)).filter((t) => !t.includes("Since May?")));
  expect(names((await copied(file, { keep: ["comments"] })).left)).toContain("comment");
});

test("the folder a workbook was saved in, who shared it and the list of changes go", async () => {
  const file = over(book([{ name: "Fees", rows: [["Gig", 27]] }]), {
    "/xl/workbook.xml": (xml) => xml.replace("<sheets>", '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x15"><x15ac:absPath xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac" url="C:\\Users\\ann\\fees\\"/></mc:Choice></mc:AlternateContent><sheets>'),
    "/xl/_rels/workbook.xml.rels": related(`<Relationship Id="rIdR" Type="${OFFICE}/revisionHeaders" Target="revisions/revisionHeaders.xml"/>`),
    "/xl/revisions/revisionHeaders.xml": `<headers ${MAIN} xmlns:r="${OFFICE}" guid="{1}"><header guid="{1}" dateTime="2027-01-02T09:00:00" maxSheetId="2" userName="Ann Lark" r:id="rId1"><sheetIdMap count="1"><sheetId val="1"/></sheetIdMap></header></headers>`,
    "/xl/revisions/_rels/revisionHeaders.xml.rels": related(`<Relationship Id="rId1" Type="${OFFICE}/revisionLog" Target="revisionLog1.xml"/>`),
    "/xl/revisions/revisionLog1.xml": `<revisions ${MAIN}><rcc rId="1" sId="1"><oc r="B1"><v>25</v></oc><nc r="B1"><v>27</v></nc></rcc></revisions>`,
  });
  const made = await copied(file);
  expect(made.took.map((h) => ("path" in h ? h.path : "in" in h ? `${h.in}: ${h.text}` : h.kind))).toEqual(["C:\\Users\\ann\\fees\\", "its list of changes: Ann Lark"]);
  expect([...partsOf(made.file).keys()].filter((n) => n.includes("revision"))).toEqual([]);
  expect(made.left).toEqual([]);
});

test("a deck goes without hidden slides, boxes beside a slide, its speaker's notes and its comments", async () => {
  const commented = over(harbour(), {
    "/ppt/_rels/presentation.xml.rels": related(`<Relationship Id="rIdA" Type="${OFFICE}/commentAuthors" Target="commentAuthors.xml"/>`),
    "/ppt/commentAuthors.xml": '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cmAuthor id="0" name="Karl Wren" initials="KW" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>',
    "/ppt/slides/_rels/slide1.xml.rels": related(`<Relationship Id="rIdC" Type="${OFFICE}/comments" Target="../comments/comment1.xml"/>`),
    "/ppt/comments/comment1.xml": '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cm authorId="0" dt="2027-03-01T09:00:00" idx="1"><p:pos x="1" y="1"/><p:text>From May?</p:text></p:cm></p:cmLst>',
  });
  const made = await copied(commented);
  expect(names(made.took)).toEqual(["comment", "hidden slide", "hidden notes", "name", "name"]);
  expect(names(made.left)).toEqual(["property"]);
  const r = await read(made.file);
  expect(r.ok && r.format === "deck" ? r.facts.slides.map((s) => s.title) : []).toEqual(["What changes", "Visitors"]);
  expect([...deckParts(made.file)].filter(([name, xml]) => /notesSlides|comment/iu.test(name) || /Karl Wren|Thank the crew|Fees by boat/u.test(xml)).map(([name]) => name)).toEqual([]);
  const kept = await copied(commented, { keep: ["hidden", "comments", "names"] });
  expect(kept.took).toEqual([]);
});

test("a deck whose every slide is hidden keeps them and says so", async () => {
  const made = await copied(deckOf([{ layout: "Title Only", pieces: [title("Fees"), textBox("Seen", 4, "Ask")], hidden: true }]));
  expect(names(made.left)).toContain("hidden slide");
});

test("a PDF goes without its notes, its author and its earlier states, and what it draws stays", async () => {
  const file = pdf([{ text: [{ at: [72, 72], words: "Rules" }], on: [{ box: [72, 72, 20, 20], keys: "/Subtype /Text /T (Karl Wren) /Contents (From May?) /Popup {m1}" }, { box: [92, 72, 90, 60], keys: "/Subtype /Popup /Parent {m0}" }, { box: [72, 172, 60, 20], keys: "/Subtype /Link /A << /S /URI /URI (https://heron.example) >>" }] }]);
  const old = latin1(file);
  const [start] = /\d+(?=\s+%%EOF)/u.exec(old) ?? [];
  const more = "5 0 obj\n<< /Title (Mooring) /Author (Tove Berg) >>\nendobj\n";
  const twice = Uint8Array.from(`${old}${more}xref\n5 1\n${String(old.length).padStart(10, "0")} 00000 n\r\ntrailer\n<< /Size 14 /Root 1 0 R /Info 5 0 R /Prev ${start} >>\nstartxref\n${old.length + more.length}\n%%EOF\n`, (c) => c.charCodeAt(0));
  const made = await copied(twice);
  expect(names(made.took)).toEqual(["comment", "name", "left_in_file"]);
  expect(names(made.left)).toEqual(["property"]);
  expect(latin1(made.file)).not.toMatch(/Karl Wren|From May|Tove Berg|Ann Teal|Popup/u);
  expect(latin1(made.file)).toContain("heron.example");
  expect((await lines(made.file))[0]).toBe("Rules");
});
