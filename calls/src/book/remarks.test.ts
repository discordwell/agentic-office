// Comments by several people on one cell: every word stands under the name of whoever wrote it, in a note and in a thread.
import { expect, test } from "vitest";
import { change, compare, read, type BookChanged, type BookComment, type BookEdit } from "../index.ts";
import { book, partsOf } from "../testing/book.ts";
import { over, related } from "../testing/over.ts";

const FEES = book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 40], ["Punt", 15]] }]);
const now = new Date("2027-04-03T09:00:00Z");
async function by(author: string, file: Uint8Array, ...edits: BookEdit[]): Promise<BookChanged> {
  const r = await change(file, edits, { author, now });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  const again = await compare(file, r.file);
  expect(again.ok && again.changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
  return r;
}
async function on(file: Uint8Array, cell = "B2"): Promise<(readonly [string, string])[]> {
  const r = await read(file, { part: "Fees" });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return (r.cells.find((c) => c.cell === cell)?.comments ?? []).map((c: BookComment) => [c.author, c.text] as const);
}
const partsChanged = (was: Uint8Array, is: Uint8Array): string[] => {
  const old = partsOf(was);
  return [...partsOf(is)].filter(([name, text]) => old.get(name) !== text).map(([name]) => name).toSorted();
};

const NS = 'xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"';
const ANN = "{11111111-1111-4111-8111-111111111111}", FIRST = "{22222222-2222-4222-8222-222222222222}";
/** Ann's comment on B2 as a thread, with the note that Excel keeps under one, here in German. */
async function threaded(): Promise<Uint8Array> {
  const { file } = await by(`tc=${FIRST}`, FEES, { cell: "Fees!B2", comment: "[Kommentarthread]\n\nIhre Version zeigt diesen Thread.\n\nKommentar:\n    Please check" });
  const type = (part: string, kind: string): string => `<Override PartName="${part}" ContentType="application/vnd.ms-excel.${kind}+xml"/>`;
  return over(file, {
    "/xl/threadedComments/threadedComment1.xml": `<ThreadedComments ${NS}><threadedComment ref="B2" dT="2027-04-02T08:00:00.00" personId="${ANN}" id="${FIRST}"><text>Please check</text></threadedComment></ThreadedComments>`,
    "/xl/persons/person.xml": `<personList ${NS}><person displayName="Ann Teal" id="${ANN}" userId="ann@quay.example" providerId="AD"/></personList>`,
    "/xl/worksheets/_rels/sheet1.xml.rels": related('<Relationship Id="rIdT" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>'),
    "/xl/_rels/workbook.xml.rels": related('<Relationship Id="rIdP" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/>'),
    "/[Content_Types].xml": (xml) => xml.replace("</Types>", `${type("/xl/threadedComments/threadedComment1.xml", "threadedcomments")}${type("/xl/persons/person.xml", "person")}</Types>`),
  });
}

test("a comment over another person's stands under the name of whoever wrote it, and a note says what stood there", async () => {
  const { file } = await by("Ann Teal", FEES, { cell: "Fees!B2", comment: "Please check" });
  // By the cell, and by the comment's line, whatever name that still has in it.
  for (const edit of [{ cell: "Fees!B2", comment: "Done" }, { line: "note:Fees!B2", text: "note on B2 by Ann Teal: Done" }] satisfies BookEdit[]) {
    const r = await by("Ben Quay", file, edit);
    expect(await on(r.file)).toEqual([["Ben Quay", "Done"]]);
    expect(r.notes).toMatchObject([{ code: "comment_replaced", line: "note:Fees!B2", said: expect.stringContaining('Ann Teal wrote "Please check"') }]);
  }
  const own = await by("Ann Teal", file, { cell: "Fees!B2", comment: "Please check row 2" });
  expect([await on(own.file), own.notes]).toEqual([[["Ann Teal", "Please check row 2"]], []]);
});

test("an answer under a note is a paragraph below its writer's name, and other words for the comment leave it there", async () => {
  const ann = await by("Ann Teal", FEES, { cell: "Fees!B2", comment: "Please check" });
  const ben = await by("Ben Quay", ann.file, { answer: "Fees!B2", text: "Done,\nsee row 3" });
  expect([await on(ben.file), ben.notes]).toEqual([[["Ann Teal", "Please check"], ["Ben Quay", "Done,\nsee row 3"]], []]);
  const [part] = partsChanged(ann.file, ben.file);
  expect(partsOf(ben.file).get(part ?? "")).toMatch(/<b\/>(?:(?!<\/rPr>).)*<\/rPr><t xml:space="preserve">\nBen Quay:<\/t>/u);
  const again = await by("Ann Teal", ben.file, { cell: "Fees!B2", comment: "Please check the fee" });
  expect(await on(again.file)).toEqual([["Ann Teal", "Please check the fee"], ["Ben Quay", "Done,\nsee row 3"]]);
  const cleo = await by("Cleo Marsh", again.file, { cell: "Fees!B2", comment: "Start anew" });
  expect(await on(cleo.file)).toEqual([["Cleo Marsh", "Start anew"]]);
  expect(cleo.notes[0]?.said).toMatch(/Ann Teal wrote "Please check the fee", and Ben Quay wrote "Done,/u);
});

test("an answer in a thread is one of its comments, by a person of the workbook, and nothing else of the thread changes", async () => {
  const file = await threaded();
  const r = await by("Ben Quay", file, { answer: "Fees!B2", text: "Done" });
  expect(await on(r.file)).toEqual([["Ann Teal", "Please check"], ["Ben Quay", "Done"]]);
  expect(partsChanged(file, r.file)).toEqual(["/xl/comments1.xml", "/xl/persons/person.xml", "/xl/threadedComments/threadedComment1.xml"]);
  const answer = partsOf(r.file).get("/xl/threadedComments/threadedComment1.xml")?.split("<threadedComment ").at(-1);
  expect([answer?.includes('dT="2027-04-03T09:00:00.00"'), answer?.includes(`parentId="${FIRST}"`)]).toEqual([true, true]);
  expect(partsOf(r.file).get("/xl/comments1.xml")).toContain("Kommentar:\n    Please check\nReply:\n    Done");
  // Ann is on the list already.
  const ann = await by("Ann Teal", r.file, { answer: "Fees!B2", text: "Thanks" });
  expect(partsChanged(r.file, ann.file)).not.toContain("/xl/persons/person.xml");
  const reworded = await by("Ann Teal", ann.file, { cell: "Fees!B2", comment: "Please check the fee" });
  expect(await on(reworded.file)).toEqual([["Ann Teal", "Please check the fee"], ["Ben Quay", "Done"], ["Ann Teal", "Thanks"]]);
  const other = await by("Ben Quay", ann.file, { cell: "Fees!B2", comment: "All settled" });
  expect([await on(other.file), other.notes.map((n) => n.code)]).toEqual([[["Ben Quay", "All settled"]], ["comment_replaced"]]);
  expect(await on((await by("Ben Quay", other.file, { cell: "Fees!B2", comment: null })).file)).toEqual([]);
});

test("a cell with no comment has none to answer", async () => {
  expect(await change(FEES, [{ answer: "Fees!B3", text: "Done" }], { author: "Ben Quay" })).toMatchObject({ ok: false, refused: [{ edit: 0, code: "comment_unknown" }] });
});

test("only a name written over an answer makes one: a quoted name, a heading in bold and a name on two lines are what they are", async () => {
  const ann = (await by("Ann Teal", FEES, { cell: "Fees!B2", comment: "Please check" })).file;
  const quoting = "Who does what\nAnn Teal:\nthe fees";
  expect(await on((await by("Ben Quay", ann, { cell: "Fees!B3", comment: quoting })).file, "B3")).toEqual([["Ben Quay", quoting]]);
  const bold = over(ann, { "/xl/comments1.xml": (xml) => xml.replace(/<text>.*<\/text>/su, '<text><r><t xml:space="preserve">Made of\n</t></r><r><rPr><b/></rPr><t>Total:</t></r><r><t xml:space="preserve">\n40 a day</t></r></text>') });
  expect(await on(bold)).toEqual([["Ann Teal", "Made of\nTotal:\n40 a day"]]);
  const answered = await by("Ben\nQuay ", ann, { answer: "Fees!B2", text: "Done" });
  expect(await on(answered.file)).toEqual([["Ann Teal", "Please check"], ["Ben Quay", "Done"]]);
});

test("the line of a comment with answers changes nothing as it was read, and any other words on it are refused with what works", async () => {
  const ann = (await by("Ann Teal", FEES, { cell: "Fees!B2", comment: "Please check" })).file;
  for (const file of [(await by("Ben Quay", ann, { answer: "Fees!B2", text: "Done" })).file, (await by("Ben Quay", await threaded(), { answer: "Fees!B2", text: "Done" })).file]) {
    const r = await read(file, { part: "Fees" });
    const text = (r.ok && r.lines.findLast((l) => l.line === "note:Fees!B2")?.text) || "";
    const same = await by("Ann Teal", file, { line: "note:Fees!B2", text });
    expect([await on(same.file), same.changes]).toEqual([[["Ann Teal", "Please check"], ["Ben Quay", "Done"]], []]);
    expect(await change(file, [{ line: "note:Fees!B2", text: `${text}!` }], { author: "Ann Teal" })).toMatchObject({ ok: false, refused: [{ code: "comment_answered" }] });
  }
});

test("new words are signed by the caller, and somebody's own go along with their name", async () => {
  const ann = (await by("Ann Teal", FEES, { cell: "Fees!B2", comment: "Please check" })).file;
  const put = (text: string): Parameters<typeof change>[1] => [{ into: "Fees", text }];
  expect(await change(ann, put("note on B3 by Ann Teal: Pay it"), { author: "Cleo Marsh" })).toMatchObject({ ok: false, refused: [{ code: "comment_name" }] });
  expect(await on((await by("Cleo Marsh", ann, { into: "Fees", text: "note on B3 by Ann Teal: Please check" })).file, "B3")).toEqual([["Ann Teal", "Please check"]]);
  // The same words by another person are that person's.
  expect(await on((await by("Ben Quay", ann, { cell: "Fees!B2", comment: "Please check" })).file)).toEqual([["Ben Quay", "Please check"]]);
});
