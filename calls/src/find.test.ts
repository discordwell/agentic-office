// Edits by words: the one place where they stand, what of their line stays, and what is said where there is no such place.
import { expect, test } from "vitest";
import { changed, named, refused, texts } from "./testing/calls.ts";
import { commented, field, ITEM, link, marked, noteMark, para, partOf, run, table, tracked, word } from "./testing/word.ts";

const bold = (text: string): string => `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const licence = word(
  para(run("The licensee pays the rent of the berth monthly.")) +
    para(run("The current rent stands in the club’s list.")) +
    para(run("The loft is ") + bold("swept weekly") + run(" by the licensee.")) +
    table([["Berth", "Dues"], ["Tern", "9 pounds"]]),
  { header: para(run("Heron Rowers")) },
);

test("words that stand in one place become others, and the rest of the line keeps its words and its look", async () => {
  const r = await changed(licence, [
    { find: "berth monthly", text: "mooring monthly" },
    { find: "is swept weekly", text: "is swept daily" },
    { find: "9 pounds", text: "12 pounds" },
    { find: "Heron", text: "Tern", part: "header" },
  ]);
  expect(await texts(r.file)).toEqual([
    "The licensee pays the rent of the mooring monthly.",
    "The current rent stands in the club’s list.",
    "The loft is **swept daily** by the licensee.",
    expect.stringContaining("⟦table"),
    "| Berth | Dues |",
    "| Tern | 12 pounds |",
    expect.stringMatching(/Tern Rowers$/u),
  ]);
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["text", 0], ["text", 1], ["text", 2], ["text", 3]]);
});

test("words are found whole, through bold, links and typed quotes, and by what a field shows", async () => {
  const file = word(
    para(marked("_Ref1", 1, run("The current list hangs in the loft.")), { props: ITEM }) +
      para(run("The list is the club’s, see ") + link("rIdList", run("the notice")) + run(" there.")) +
      para(run("Clause ") + field("REF _Ref1 \\r \\h", "1") + run(" binds all members.")) +
      para(run("Rent is due") + noteMark(1) + run(" in May.")),
    { links: { rIdList: "https://example.org/list" }, footnotes: { 1: "By noon." } },
  );
  const r = await changed(file, [
    { find: "rent is due in May", text: "rent is due in June" },
    { find: "Rent is due in May", text: "Rent is due in June" },
    { find: "the club's, see the notice", text: "the club's, see the board" },
    { find: "Clause 1 binds all", text: "Clause 1 binds most" },
  ], { allOrNothing: false });
  expect(r.refused.map((x) => [x.edit, x.code])).toEqual([[0, "words_not_found"]]);
  expect((await texts(r.file)).slice(1, 4)).toEqual([
    "The list is the club’s, see [the board](https://example.org/list) there.",
    expect.stringMatching(/^Clause ⟦field REF: "1"⟧ binds most members\.$/u),
    "Rent is due[^1] in June.",
  ]);
});

test("several edits by words of one line are one change, which names them all", async () => {
  const r = await changed(licence, [
    { find: "monthly", text: "in May" },
    { find: "licensee pays", text: "member pays" },
    { find: "the club’s", text: "the club’s" },
  ]);
  expect((await texts(r.file))[0]).toBe("The member pays the rent of the berth in May.");
  expect(r.changes.map((c) => [c.kind, c.edit, c.edits])).toEqual([["text", 0, [0, 1]]]);
  expect(r.notes.map((n) => [n.code, n.said.slice(0, 6)])).toEqual([["nothing_to_change", "Edit 2"]]);
  const twice = await refused(licence, [{ find: "the rent of", text: "the dues of" }, { find: "rent of the", text: "price of the" }]);
  expect(twice.refused).toMatchObject([{ edit: 1, code: "words_named_twice" }]);
  const line = { line: await named(licence, "pays"), text: "The licensee pays." };
  expect((await refused(licence, [{ find: "monthly", text: "in May" }, line])).refused).toMatchObject([{ edit: 0, code: "line_named_twice" }]);
});

test("words in several places are refused with their lines, and the longer words it names stand in one", async () => {
  const { refused: some } = await refused(licence, [{ find: "rent", text: "dues" }]);
  expect(some).toMatchObject([
    { edit: 0, code: "words_in_places", lines: [{ part: "body", text: "The licensee pays the rent of the berth monthly." }, { text: "The current rent stands in the club’s list." }] },
  ]);
  const [longer = "", in_ = ""] = /as "([^"]+)" in (\w+)/u.exec(some[0]?.said ?? "")?.slice(1) ?? [];
  expect(in_).toBe(some[0]?.lines?.[0]?.line);
  expect((await changed(licence, [{ find: longer, text: longer.replace("rent", "dues") }])).changes).toMatchObject([{ now: "The licensee pays the dues of the berth monthly." }]);
});

test("words that stand nowhere are refused with the nearest line", async () => {
  const { refused: some } = await refused(licence, [{ find: "the rent of the boat monthly", text: "x" }]);
  expect(some).toMatchObject([{ code: "words_not_found" }]);
  expect(some[0]?.lines?.[0]?.line).toBe(await named(licence, "pays"));
  expect(some[0]?.said).toContain('"The licensee pays the rent of the berth monthly."');
  expect((await refused(licence, [{ find: "Heron", text: "Tern", part: "body" }])).refused).toMatchObject([{ code: "words_not_found", lines: [] }]);
});

test("a number that a field shows is not written over by words", async () => {
  const file = word(para(marked("_Ref1", 1, run("A berth may not be let.")), { props: ITEM }) + para(run("Clause ") + field("REF _Ref1 \\r \\h", "1") + run(" binds all.")));
  expect((await refused(file, [{ find: "Clause 1", text: "Clause 2" }])).refused).toMatchObject([{ edit: 0, code: "words_in_field" }]);
});

test("new words that look like the notation or a number of an item are words, and a tracked edit marks only what changed", async () => {
  const file = word(para(run("Boats") + run(" are kept dry.")) + para(commented(3, run("The gate is shut.")) + tracked("ins", 9, " Always.")), { comments: { 3: "By whom?" } });
  const r = await changed(file, [{ find: "Boats are", text: "12\\. \\*Gigs\\* are" }, { find: "shut", text: "locked" }], { tracked: true });
  expect((await texts(r.file)).map((t) => t.replaceAll("\\", ""))).toEqual(["12. *Gigs* are kept dry.", "The gate is locked. Always."]);
  const xml = partOf(r.file);
  expect(xml).toMatch(/<w:delText[^>]*>shut<\/w:delText>/u);
  expect(xml).toContain('<w:commentRangeStart w:id="3"/>');
  expect(xml).not.toMatch(/<w:delText[^>]*>[^<]*kept/u);
});
