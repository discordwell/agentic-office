// Comments of a deck: read on the line they stand on, put, answered, settled, opened again and taken out, in the kind the
// deck has, with every other part the same bytes.
import { expect, test } from "vitest";
import type { DeckComment, DeckEdit } from "../index.ts";
import { commented, harbour, partsOf, withPart, withParts } from "../testing/deck.ts";
import { changed, differing, lineWith, reading, refusal } from "../testing/edits.ts";

const NOW = { author: "Bo Reed", now: new Date("2027-05-05T10:00:00Z") };
const commentsIn = async (file: Uint8Array): Promise<(DeckComment & { readonly on: string })[]> =>
  (await reading(file)).lines.flatMap((l) => (l.comments ?? []).map((c) => ({ ...c, on: l.line })));
const told = async (file: Uint8Array, edits: readonly DeckEdit[]): Promise<{ readonly file: Uint8Array; readonly said: unknown[] }> => {
  const done = await changed(file, edits, NOW);
  expect(done.notes).toEqual([]);
  return { file: done.file, said: done.changes.map((c) => [c.kind, c.was, c.now, c.what, c.edit]) };
};

/** The harbour's plan with a comment of the kind PowerPoint wrote before 2021. */
const older = (): Uint8Array => {
  const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
  const type = "application/vnd.openxmlformats-officedocument.presentationml";
  return withParts(harbour(), [
    { part: "/ppt/comments/comment1.xml", xml: `<p:cmLst xmlns:p="${P}"><p:cm authorId="0" dt="2015-05-03T10:04:02.505" idx="3"><p:pos x="10" y="20"/><p:text>Too long</p:text></p:cm></p:cmLst>`, type: `${type}.comments+xml`, of: "/ppt/slides/slide1.xml", rel: "comments", id: "rIdC1" },
    { part: "/ppt/commentAuthors.xml", xml: `<p:cmAuthorLst xmlns:p="${P}"><p:cmAuthor id="0" name="Ann Teal" initials="AT" lastIdx="3" clrIdx="0"/></p:cmAuthorLst>`, type: `${type}.commentAuthors+xml`, of: "/ppt/presentation.xml", rel: "commentAuthors", id: "rIdA1" },
  ]);
};

test("a comment stands on its box with its answers, and an older one on its slide", async () => {
  const [ann, date] = ["Ann Teal", "2027-05-04T09:00:00.000"];
  const file = commented();
  expect(await commentsIn(file)).toEqual([
    { id: "{22222222-2222-2222-2222-222222222222}", author: ann, date, text: "Is this agreed?", settled: false, answers: [{ id: "{33333333-3333-3333-3333-333333333333}", author: ann, date, text: "It is agreed" }], on: (await lineWith(file, "What changes")).line },
  ]);
  expect(await commentsIn(older())).toEqual([{ id: "0.3", author: ann, date: "2015-05-03T10:04:02.505", text: "Too long", settled: false, answers: [], on: (await reading(older())).lines[0]?.line }]);
});

test("the first comments of a deck go on a slide and a box, by the author given, and the last one out takes its parts along", async () => {
  const file = harbour();
  const [slide, box] = [(await reading(file)).lines[0]?.line ?? "", (await lineWith(file, "Counted at the gate")).line];
  const put = await told(file, [{ comment: slide, text: "Too long?" }, { comment: box, text: "By whom?\nAsk <the crew> & co." }]);
  expect(put.said).toEqual([["comment", null, "Bo Reed: Too long?", undefined, 0], ["comment", null, "Bo Reed: By whom?↵Ask <the crew> & co.", undefined, 1]]);
  const all = await commentsIn(put.file);
  expect(all.map(({ on, author, date, text }) => ({ on, author, date, text }))).toEqual([
    { on: slide, author: "Bo Reed", date: "2027-05-05T10:00:00.000", text: "Too long?" },
    { on: box, author: "Bo Reed", date: "2027-05-05T10:00:00.000", text: "By whom?\nAsk <the crew> & co." },
  ]);
  const out = await told(put.file, all.map((c) => ({ uncomment: c.id })));
  expect(await commentsIn(out.file)).toEqual([]);
  expect([...partsOf(out.file).keys()].filter((p) => p.includes("/comments/"))).toEqual([]);
  expect(partsOf(out.file).get("/ppt/slides/slide3.xml")).not.toContain("commentRel");
  expect(partsOf(out.file).get("/[Content_Types].xml")).not.toContain("/ppt/comments/");
});

test("a comment is answered and settled in one call, opened again, and goes with its answers", async () => {
  const file = commented();
  const [{ id = "" } = {}] = await commentsIn(file);
  const done = await told(file, [{ answer: id, text: "Since May" }, { settle: id }]);
  expect(done.said).toEqual([["comment", "Ann Teal: Is this agreed?", "Ann Teal: Is this agreed? (settled)", undefined, 1], ["comment", null, "Bo Reed: Since May", undefined, 0]]);
  expect(differing(file, done.file)).toEqual(["/ppt/authors.xml", "/ppt/comments/modernComment_100_0.xml"]);
  const [now] = await commentsIn(done.file);
  expect([now?.settled, now?.answers.map((a) => `${a.author}: ${a.text}`)]).toEqual([true, ["Ann Teal: It is agreed", "Bo Reed: Since May"]]);
  expect((await told(done.file, [{ reopen: id }])).said).toEqual([["comment", "Ann Teal: Is this agreed? (settled)", "Ann Teal: Is this agreed?", undefined, 0]]);
  expect((await told(done.file, [{ uncomment: now?.answers[1]?.id ?? "" }])).said).toEqual([["comment", "Bo Reed: Since May", null, undefined, 0]]);
  expect((await told(file, [{ uncomment: id }])).said).toEqual([["comment", "Ann Teal: Is this agreed?", null, undefined, 0], ["comment", "Ann Teal: It is agreed", null, undefined, 0]]);
});

test("a deck with older comments gets older ones, which are answered and not settled", async () => {
  const file = older();
  const done = await told(file, [{ answer: "0.3", text: "Cut in half" }, { comment: (await lineWith(file, "What changes")).line, text: "So?" }]);
  expect((await commentsIn(done.file)).map((c) => [c.id, c.author, c.text, c.answers.map((a) => [a.author, a.text])])).toEqual([["0.3", "Ann Teal", "Too long", [["Bo Reed", "Cut in half"]]], ["1.2", "Bo Reed", "So?", []]]);
  expect(partsOf(done.file).get("/ppt/commentAuthors.xml")).toContain('name="Bo Reed" initials="BR" lastIdx="2"');
  expect(await refusal(file, [{ settle: "0.3" }])).toEqual([expect.objectContaining({ edit: 0, code: "comment_kind" })]);
});

test("comments beside other edits: words change under them, a box that goes leaves its own at the slide, and what contradicts is refused", async () => {
  const file = commented();
  const [{ id = "", on = "" } = {}] = await commentsIn(file);
  const slide = (await reading(file)).lines[0]?.line ?? "";
  const words = await told(file, [{ line: on, words: "What stays" }, { settle: id }]);
  expect(words.said).toEqual([["comment", "Ann Teal: Is this agreed?", "Ann Teal: Is this agreed? (settled)", undefined, 1], ["text", expect.any(String), expect.stringContaining("What stays"), undefined, 0]]);
  const gone = await told(file, [{ remove: on }]);
  expect(gone.said).toEqual([["removed", expect.any(String), null, undefined, 0]]);
  expect((await commentsIn(gone.file)).map((c) => [c.on, c.text, c.answers.length])).toEqual([[slide, "Is this agreed?", 1]]);
  const codes = async (edits: readonly DeckEdit[]): Promise<unknown> => ((await refusal(file, edits)) as { code: string }[]).map((r) => r.code);
  expect(await codes([{ comment: on, text: "So?" }, { remove: on }])).toEqual(["line_removed"]);
  expect(await codes([{ remove: slide }, { answer: id, text: "So?" }])).toEqual(["line_removed"]);
  expect(await codes([{ answer: id, text: "So?" }, { uncomment: id }])).toEqual(["comment_removed"]);
  expect(await codes([{ settle: "7.7" }])).toEqual(["comment_unknown"]);
  expect(await codes([{ comment: on, text: " " }])).toEqual(["text_empty"]);
});

test("an older comment gets a number of its own where the file counts too low, and a part that two slides name goes from both", async () => {
  const low = withPart(older(), "/ppt/commentAuthors.xml", (xml) => xml.replace('lastIdx="3"', 'lastIdx="1"'));
  const put = await changed(low, [{ comment: (await reading(low)).lines[0]?.line ?? "", text: "So?" }], { ...NOW, author: "Ann Teal" });
  expect((await commentsIn(put.file)).map((c) => [c.id, c.text])).toEqual([["0.3", "Too long"], ["0.4", "So?"]]);
  const named = `<Relationship Id="rIdC9" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_100_0.xml"/></Relationships>`;
  const shared = withPart(commented(), "/ppt/slides/_rels/slide2.xml.rels", (xml) => xml.replace("</Relationships>", named));
  const [first] = await commentsIn(shared);
  const out = await changed(shared, [{ uncomment: first?.id ?? "" }], NOW);
  expect([...partsOf(out.file)].filter(([, xml]) => xml.includes("modernComment"))).toEqual([]);
});

test("a comment on a box that goes to another slide in the same call is refused in either order", async () => {
  const file = harbour();
  const { lines } = await reading(file);
  const [box, slide] = [(await lineWith(file, "Counted at the gate")).line, lines[0]?.line ?? ""];
  const edits: DeckEdit[] = [{ comment: box, text: "So?" }, { move: box, after: slide }];
  for (const both of [edits, edits.toReversed()]) expect(await refusal(file, both)).toMatchObject([{ edit: 1, code: "line_named_twice" }]);
});
