// The comments of a file read on their lines, and what a call makes of them: new ones, answers, settled and open again,
// other words, taken out. And a colleague's comment on words that an edit changes: it is on them still, and on what
// stands there when the change is accepted or rejected.
import { expect, test } from "vitest";
import type { Change, Comment, Edit } from "./index.ts";
import { changed, decided, linesOf, named, refused, texts } from "./testing/calls.ts";
import { commented, control, field, para, partOf, run, table, textBox, word } from "./testing/word.ts";

/** The words of the body from a comment's first mark to its last, those of a pending deletion too. */
function commentOn(file: Uint8Array): string | null {
  const on = /<w:commentRangeStart\b[^>]*>(.*?)<w:commentRangeEnd\b/su.exec(partOf(file))?.[1];
  return on === undefined ? null : [...on.matchAll(/<w:(?:t|delText)\b[^>]*>([^<]*)</gu)].map((m) => m[1]).join("");
}
const berth = word(
  para(run("Rent is due ") + commented(3, run("monthly")) + run(" in advance.")) + para(run("Dogs are kept on a lead.")),
  { comments: { 3: "Is it not yearly?" } },
);
const edit = async (text: string): Promise<Edit[]> => [{ line: await named(berth, "Rent"), text }];

test("a comment on words that a tracked edit takes out is on them alone when that is rejected", async () => {
  for (const text of ["Nobody pays any more.", "Rent is due in advance.", "Rent is due yearly in advance.", "Rent was paid yearly at once."]) {
    const { file } = await changed(berth, await edit(text), { tracked: true });
    const rejected = await decided(file, "reject");
    expect(await texts(rejected)).toEqual(await texts(berth));
    expect(commentOn(rejected)).toBe("monthly");
    expect(commentOn(await decided(file, "accept"))).not.toBeNull();
  }
});

test("a comment on a paragraph that a tracked edit takes out stays on it, and on no other", async () => {
  const { file } = await changed(berth, [{ remove: await named(berth, "Rent") }], { tracked: true });
  expect(commentOn(file)).toBe("monthly");
  const rejected = await decided(file, "reject");
  expect([await texts(rejected), commentOn(rejected)]).toEqual([await texts(berth), "monthly"]);
});

test("a comment begun or ended inside a word stays on its own letters when the word changes", async () => {
  const cases = [
    ["Rent rises by ", "10", "% a year.", "10", "12", "12"],
    ["The fee is €", "100", " a day.", "100", "250", "250"],
    ["It is Tove", "'s", " boat.", "Tove", "Ann", "'s"],
    ["Rent is ", "due monthly", ", in advance.", "monthly,", "yearly;", "due yearly"],
    ["Rent is due ", "monthly", " in advance.", "due monthly in", "paid yearly at", "yearly"],
  ] as const;
  for (const tracked of [false, true])
    for (const [before, on, after, from, to, then] of cases) {
      const file = word(para(run(before) + commented(3, run(on)) + run(after)), { comments: { 3: "Why?" } });
      const text = `${before}${on}${after}`.replace(from, to);
      const r = await changed(file, [{ line: await named(file, after.trim()), text }], { tracked });
      expect(commentsIn(await linesOf(r.file)).map((c) => c.on)).toEqual([then]);
      if (tracked) expect(commentOn(await decided(r.file, "reject"))).toBe(on);
    }
});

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

test("a comment on several paragraphs is on the line it begins on, with the words of each", async () => {
  const start = '<w:commentRangeStart w:id="3"/>';
  const end = '<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>';
  const file = word(para(run("Rent ") + start + run("is due.")) + para(run("Dogs are") + end + run(" welcome.")), { comments: { 3: "Both?" } });
  expect((await linesOf(file)).map((l) => l.comments.map((c) => c.on))).toEqual([["is due.\nDogs are"], []]);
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

test("a comment on a line that a tracked edit takes out is answered, settled or taken out in the same call", async () => {
  const remove = { remove: await named(quay, "Rent") };
  for (const [edit, kind] of [[{ answer: "cmt:3", text: "Agreed." }, "answered"], [{ settle: "cmt:3" }, "settled"], [{ uncomment: "cmt:3" }, "uncommented"]] as const)
    expect((await changed(quay, [remove, edit], { tracked: true })).changes.map((c) => [c.kind, c.edit])).toEqual([["removed", 0], [kind, 1]]);
  expect((await changed(quay, [remove, { uncomment: "cmt:3" }])).changes.map((c) => [c.kind, c.edit])).toEqual([["removed", 0], ["uncommented", 1]]);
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

test("a comment is on the line its words begin on, though its marks begin before", async () => {
  const early = word(para(run("Heading") + from(3)) + para(run("Rent is due.") + to(3)), WHY);
  const round = word(`${from(3)}${para(run("Rent is due."))}<w:commentRangeEnd w:id="3"/>${para(`<w:r><w:commentReference w:id="3"/></w:r>${run("Third.")}`)}`, WHY);
  for (const file of [early, round]) expect((await linesOf(file)).flatMap((l) => l.comments.map((c) => [l.text, c.on]))).toEqual([["Rent is due.", "Rent is due."]]);
  const r = await changed(round, [{ after: await named(round, "Rent"), text: "Another matter." }]);
  expect(await onIn(r.file)).toEqual(["Rent is due."]);
});

test("a table that holds another with a comment is struck and given back whole", async () => {
  const inner = table([["Keys", "Inner"]]).replace(run("Keys"), commented(1, run("Keys")));
  const file = word(table([["Outer", "Shed"]]).replace(para(run("Outer")), para(run("Outer")) + inner + para(run("After"))) + para(run("End")), { comments: { 1: "Which shed?" } });
  const [whole] = await linesOf(file);
  const struck = await changed(file, [{ remove: whole?.line ?? "" }], { tracked: true });
  expect((await linesOf(struck.file)).flatMap((l) => l.comments.map((c) => c.text))).toEqual(["Which shed?"]);
  expect(partOf(await decided(struck.file, "reject"))).toBe(partOf(file));
  expect(partOf(await decided(struck.file, "accept"))).not.toContain("comment");
});

test("a struck row that is accepted leaves the comments that began above it on the rows above, each with its own mark", async () => {
  const [open, close] = [(k: number): string => `<w:commentRangeStart w:id="${k}"/>`, (k: number): string => `<w:commentRangeEnd w:id="${k}"/><w:r><w:commentReference w:id="${k}"/></w:r>`];
  const file = word(table([["What", "Where"], ["Oars", "Shed"], ["Keys", "Loft"]]).replace(run("What"), open(1) + run("What")).replace(run("Oars"), open(2) + run("Oars")).replace(run("Loft"), run("Loft") + close(1) + close(2)) + para(run("End")), { comments: { 1: "Which?", 2: "Whose?" } });
  const struck = await changed(file, [{ remove: await named(file, "Loft") }], { tracked: true });
  const on = async (of: Uint8Array): Promise<unknown[]> => (await linesOf(of)).flatMap((l) => l.comments.map((c) => [c.text, c.on]));
  expect(await on(await decided(struck.file, "accept"))).toEqual([["Which?", "What\nWhere\nOars\nShed"], ["Whose?", "Oars\nShed"]]);
  expect(partOf(await decided(struck.file, "reject"))).toBe(partOf(file));
});

test("a comment that begins in an empty line which ends a section is on the first words under it, and one there alone on that line", async () => {
  const land = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>';
  const [start, end] = ['<w:commentRangeStart w:id="1"/>', '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>'];
  const on = async (...body: readonly string[]): Promise<number[]> => (await linesOf(word(body.join(""), { comments: { 1: "Which gate?" } }))).map((l) => l.comments.length);
  expect(await on(para(start, { props: land }), para(run("The gate is shut.") + end))).toEqual([0, 1]);
  expect(await on(para(start + end, { props: land }), para(run("The gate is shut.")))).toEqual([1, 0]);
});
