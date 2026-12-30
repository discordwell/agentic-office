// The comments of a file read on their lines, and what a call makes of them: new ones, answers, settled and open again,
// other words, taken out; and what becomes of one whose words or line an edit takes.
import { expect, test } from "vitest";
import type { Change, Comment, Edit } from "./index.ts";
import { changed, decided, linesOf, named, refused, texts } from "./testing/calls.ts";
import { commented, control, field, para, partOf, run, table, textBox, word } from "./testing/word.ts";

const berth = word(
  para(run("Rent is due ") + commented(3, run("monthly")) + run(" in advance.")) + para(run("Dogs are kept on a lead.")),
  { comments: { 3: "Is it not yearly?" } },
);
const edit = async (text: string): Promise<Edit[]> => [{ line: await named(berth, "Rent"), text }];

const commentsIn = (lines: readonly { readonly comments: readonly Comment[] }[]): Comment[] => lines.flatMap((l) => l.comments);
const told = (changes: readonly Change[]): unknown[] =>
  changes.map((c) => [c.kind, "comment" in c ? c.comment : null, c.was, c.now, c.followed === true ? "followed" : c.edit]);
/** A file as programs write it that know no answers: comments.xml alone, and no ids of its paragraphs. */
const quay = word(
  para(run("Rent is due ") + commented(3, run("monthly")) + run(" in advance.")) +
    para(run("Dogs are kept on a lead, and a lead is short.")) +
    table([["Gate", "12"]]),
  { comments: { 3: "Is it not yearly?" } },
);

test("a comment is read on its line with its words, those it stands on and its answers", async () => {
  expect((await linesOf(quay))[0]?.comments).toEqual([
    { id: "cmt:3", author: "Tove Berg", date: "2027-03-01T09:00:00Z", text: "Is it not yearly?", on: "monthly", settled: false, answers: [] },
  ]);
  const { file } = await changed(quay, [{ answer: "cmt:3", text: "No.\nSee the list." }]);
  const [first] = commentsIn(await linesOf(file));
  expect(first?.answers).toEqual([{ id: "cmt:4", author: "Ann Teal", date: "2027-03-02T09:00:00Z", text: "No.\nSee the list." }]);
  const [second] = commentsIn(await linesOf((await changed(file, [{ answer: "cmt:4", text: "I did." }])).file));
  expect(second?.answers.map((a) => a.text)).toEqual(["No.\nSee the list.", "I did."]);
});

test("comments are written on a line, on words of it and on a row, and only the text's marks change in the body", async () => {
  const [dogs, gate] = [await named(quay, "Dogs"), await named(quay, "Gate")];
  const r = await changed(quay, [
    { comment: dogs, text: "All of it?" },
    { comment: dogs, on: "a lead", nth: 2, text: "How short?" },
    { comment: gate, on: "12", text: "Euros?" },
  ]);
  expect(told(r.changes)).toEqual([
    ["commented", "cmt:4", null, "All of it?", 0],
    ["commented", "cmt:5", null, "How short?", 1],
    ["commented", "cmt:6", null, "Euros?", 2],
  ]);
  expect(commentsIn(await linesOf(r.file)).map((c) => [c.text, c.on])).toEqual([
    ["Is it not yearly?", "monthly"],
    ["All of it?", "Dogs are kept on a lead, and a lead is short."],
    ["How short?", "a lead"],
    ["Euros?", "12"],
  ]);
  expect(await texts(r.file)).toEqual(await texts(quay));
});

test("a comment's words are the ones the line has with the call's other edits", async () => {
  const rent = await named(quay, "Rent");
  const r = await changed(quay, [{ comment: rent, on: "yearly", text: "Since when?" }, { line: rent, text: "Rent is due yearly in advance." }]);
  expect(commentsIn(await linesOf(r.file)).map((c) => c.on)).toEqual(["yearly", "yearly"]);
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["text", 1], ["commented", 0]]);
});

test("a comment is settled, opened again, given other words and taken out with its answers, or an answer alone", async () => {
  const [mine] = [await changed(quay, [{ answer: "cmt:3", text: "No." }, { settle: "cmt:3" }, { answer: "cmt:3", text: "Never." }])];
  const [one] = commentsIn(await linesOf(mine.file));
  expect([one?.settled, one?.answers.map((a) => a.text)]).toEqual([true, ["No.", "Never."]]);
  const next = await changed(mine.file, [{ reopen: "cmt:3" }, { reword: "cmt:4", text: "Not at all." }, { uncomment: "cmt:5" }]);
  expect(told(next.changes)).toEqual([
    ["uncommented", "cmt:5", "Never.", null, 2],
    ["reopened", "cmt:3", "Is it not yearly?", "Is it not yearly?", 0],
    ["reworded", "cmt:4", "No.", "Not at all.", 1],
  ]);
  const gone = await changed(next.file, [{ uncomment: "cmt:3" }]);
  expect(told(gone.changes)).toEqual([
    ["uncommented", "cmt:3", "Is it not yearly?", null, 0],
    ["uncommented", "cmt:4", "Not at all.", null, 0],
  ]);
  expect(commentsIn(await linesOf(gone.file))).toEqual([]);
  expect(partOf(gone.file)).not.toMatch(/comment(?:Range|Reference)/u);
});

test("a comment that goes with its line is told as following from that", async () => {
  const r = await changed(quay, [{ remove: await named(quay, "Rent") }]);
  expect(told(r.changes)).toEqual([
    ["removed", null, "Rent is due monthly in advance.", null, 0],
    ["uncommented", "cmt:3", "Is it not yearly?", null, "followed"],
  ]);
});

test("a picture that stands alone takes a comment, and shows it", async () => {
  const picture =
    '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="s1" style="width:20pt;height:20pt"><v:imagedata r:id="rIdNone" o:title="" xmlns:o="urn:schemas-microsoft-com:office:office"/></v:shape></w:pict></w:r>';
  const file = word(para(run("The quay:")) + para(picture));
  const [, line] = await linesOf(file);
  const r = await changed(file, [{ comment: line?.line ?? "", text: "Is it ours?" }]);
  const now = await linesOf(r.file);
  expect(now[1]?.comments.map((c) => c.text)).toEqual(["Is it ours?"]);
  expect((await changed(r.file, [{ settle: "cmt:1" }])).changes.map((c) => c.kind)).toEqual(["settled"]);
});

test("what cannot be done to a comment is refused with what would work", async () => {
  const [dogs, rent] = [await named(quay, "Dogs"), await named(quay, "Rent")];
  const codeOf = async (...edits: Edit[]): Promise<string[]> => (await refused(quay, edits)).refused.map((r) => r.code);
  expect(await codeOf({ comment: dogs, on: "a cat", text: "Where?" })).toEqual(["words_unknown"]);
  expect((await refused(quay, [{ comment: dogs, on: "a lead", text: "Which?" }])).refused).toEqual([
    { edit: 0, code: "words_ambiguous", said: 'The line holds "a lead" 2 times: say with `nth` which one is meant, from 1 to 2.' },
  ]);
  expect(await codeOf({ settle: "cmt:9" })).toEqual(["comment_unknown"]);
  expect(await codeOf({ reword: "cmt:3", text: "Mine now." })).toEqual(["not_yours"]);
  expect(await codeOf({ uncomment: "cmt:3" }, { answer: "cmt:3", text: "Wait." })).toEqual(["thing_named_twice"]);
  expect(await codeOf({ remove: rent }, { answer: "cmt:3", text: "Wait." })).toEqual(["line_removed"]);
  expect((await changed(quay, [{ reopen: "cmt:3" }])).notes.map((n) => n.code)).toEqual(["nothing_to_change"]);
});

const from = (id: number): string => `<w:commentRangeStart w:id="${id}"/>`;
const to = (id: number): string => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const WHY = { comments: { 3: "Why?" } };
const onIn = async (file: Uint8Array): Promise<string[]> => commentsIn(await linesOf(file)).map((c) => c.on);

test("a comment over several lines stays on those that are left when the one it ends on goes", async () => {
  const lines = word(para(run("One ") + from(3) + run("two.")) + para(run("three") + to(3) + run(" four.")) + para(run("End.")), WHY);
  const cell = (runs: string): string => `<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(runs)}</w:tc></w:tr>`;
  const rows = word(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${cell(from(3) + run("two."))}${cell(run("three") + to(3))}</w:tbl>${para(run("End."))}`, WHY);
  for (const file of [lines, rows]) {
    const edit = { remove: await named(file, "three") };
    const direct = await changed(file, [edit]);
    expect([await onIn(direct.file), direct.changes.map((c) => c.kind)]).toEqual([["two."], ["removed"]]);
    const { file: pending } = await changed(file, [edit], { tracked: true });
    expect(await onIn(await decided(pending, "reject"))).toEqual(["two.\nthree"]);
  }
  const { file: pending } = await changed(lines, [{ remove: await named(lines, "three") }], { tracked: true });
  expect([await onIn(pending), await onIn(await decided(pending, "accept"))]).toEqual([["two."], ["two."]]);
});

test("an answer to a comment on struck words reaches the word beside them, and a note says so", async () => {
  const rent = await named(quay, "Rent");
  const r = await changed(quay, [{ line: rent, text: "Rent is due in advance." }, { answer: "cmt:3", text: "Dropped." }], { tracked: true });
  expect(r.notes.map((n) => n.code)).toEqual(["comment_reaches"]);
  expect(r.notes[0]?.said).toContain('it reaches "due" beside them');
  expect(await onIn(await decided(r.file, "reject"))).toEqual(["due monthly"]);
});

test("a comment inside a control, a text box or a field is read, and one is put on the words a field shows", async () => {
  const inside = word(
    para(run("Name: ") + control(6, commented(3, run("Bo")))) + para(textBox(para(commented(4, run("Boxed"))))) + para(run("As clause ") + field("REF x", "4.2") + run(" says.")),
    { comments: { 3: "Who?", 4: "Where?" } },
  );
  expect(commentsIn(await linesOf(inside)).map((c) => [c.text, c.on])).toEqual([["Who?", "Bo"], ["Where?", "Boxed"]]);
  const r = await changed(inside, [{ answer: "cmt:3", text: "Bo Lind." }, { answer: "cmt:4", text: "There." }, { comment: await named(inside, "clause"), on: "4.2", text: "Still?" }]);
  expect(r.changes.map((c) => c.kind)).toEqual(["answered", "answered", "commented"]);
  expect((await refused(inside, [{ comment: await named(inside, "Name"), on: "o", text: "x" }])).refused[0]).toMatchObject({ code: "words_inside" });
});

