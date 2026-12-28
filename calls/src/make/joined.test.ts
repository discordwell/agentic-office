// make, Word files joined: in their order, each as it looks or all in one look, a title line left out, a part that goes
// on where the one before ends, one set of heads, and what is said of each part.
import { DEFAULT_LIMITS, openPackage, PartPlan, relationshipsOf, replaceParts, savePackage, unreadPart } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { make, read, type MadeJoined, type WordOfParts } from "../index.ts";
import { field, HEADING, ITEM, marked, noteMark, para, partOf, run, word } from "../testing/word.ts";

const NOW = new Date("2027-03-02T09:00:00Z");
const TITLE = '<w:pStyle w:val="Title"/>';
const RULES = word(para(run("House rules"), { props: TITLE }) + para(run("The loft is swept weekly.")), { header: para(run("Rules")) });
const FEES = word(para(run("Fees"), { props: HEADING }) + para(run("A gig costs 27.")), { header: para(run("Fees, page ") + field("PAGE", "1") + run(" of ") + field("NUMPAGES", "1")) });
/** The file with one more style. */
function withStyle(file: Uint8Array, xml: string): Uint8Array {
  const r = openPackage(file, DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  const styles = "/word/styles.xml" as PartName;
  const made = replaceParts(r.doc, [{ part: styles, text: partOf(file, styles).replace("</w:styles>", `${xml}</w:styles>`) }]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}
/** The file without its part of this kind. */
function without(file: Uint8Array, kind: string): Uint8Array {
  const r = openPackage(file, DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  const plan = new PartPlan(r.doc);
  const main = "/word/document.xml" as PartName;
  for (const x of relationshipsOf(r.doc, main)) if (x.type.endsWith(`/${kind}`)) plan.unrelate(main, x.id);
  const made = plan.build();
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}
const texts = async (file: Uint8Array): Promise<string[]> => {
  const r = await read(file, { part: "body" });
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.lines.map((l) => l.text);
};
async function joined(parts: WordOfParts["parts"], more: Partial<WordOfParts> = {}): Promise<MadeJoined> {
  const r = await make({ as: "word", parts, now: NOW, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  expect(unreadPart(parts[0]?.file ?? new Uint8Array(), r.file)).toBeNull();
  return r;
}
const sections = (file: Uint8Array): string[] => partOf(file).match(/<w:sectPr[\s\S]*?<\/w:sectPr>/gu) ?? [];

test("files stand one after another, each on a new page with its own heads, and the answer says where each is", async () => {
  const made = await joined([{ file: RULES, name: "Rules" }, { file: FEES, name: "Fees" }]);
  const all = await read(made.file, { part: "body" });
  const lines = all.ok ? all.lines : [];
  const at = (line: string | null): string | undefined => lines.find((l) => l.line === line)?.text;
  expect(made.parts.map((p) => [p.name, at(p.from), p.title])).toEqual([["Rules", "[Title] House rules", null], ["Fees", "# Fees", null]]);
  expect(at(made.parts[1]?.to ?? null)).toBe("A gig costs 27.");
  expect(sections(made.file)).toHaveLength(2);
  expect(sections(made.file)[1]).toMatch(/headerReference.*w:start="1"/su);
});

test("a title line stays behind where that is asked, and is said to be missing where a file has none", async () => {
  const made = await joined([{ file: RULES, name: "Rules", title: false }, { file: word(para(run("Only words here."))), name: "Words", title: false }]);
  expect((await texts(made.file)).filter((t) => !t.includes("⟦section break"))).toEqual(["The loft is swept weekly.", "Only words here."]);
  expect(made.parts.map((p) => p.title)).toEqual(["House rules", null]);
  expect(made.notes.map((n) => n.code)).toEqual(["no_title"]);
});

test("a part that starts no page goes on under the heads and the page count of the one before it", async () => {
  const made = await joined([{ file: RULES, name: "Rules" }, { file: FEES, name: "Fees", newPage: false }]);
  const [, second] = sections(made.file);
  expect(second).toContain('<w:type w:val="continuous"/>');
  expect(second).not.toMatch(/headerReference|w:start=/u);
  expect((await read(made.file, { find: "Fees, page" })) as object).toMatchObject({ lines: [] });
});

test("page numbers go through where that is asked, and a count of pages counts them all", async () => {
  const made = await joined([{ file: RULES, name: "Rules" }, { file: FEES, name: "Fees" }], { pageNumbers: "through" });
  expect(sections(made.file)[1]).not.toContain("w:start=");
  const head = await read(made.file, { part: "header", find: "Fees, page" });
  expect(head.ok && head.lines[0]?.text).toContain("NUMPAGES");
});

test("all of them take the look of another file, and its heads where they are to have one", async () => {
  const styles = (color: string): Uint8Array => word(para(run("Theirs"), { props: HEADING }), { header: para(run(`House ${color}`)) });
  const like = styles("blue");
  const made = await joined([{ file: RULES, name: "Rules" }, { file: FEES, name: "Fees" }], { like, heads: "one" });
  const [one, two] = sections(made.file);
  expect(one).toContain("headerReference");
  expect(two).not.toContain("headerReference");
  const heads = await read(made.file, { part: "header" });
  expect(heads.ok && heads.lines.map((l) => l.text)).toEqual([expect.stringMatching(/House blue$/u)]);
  expect(await texts(made.file)).not.toContain("# Theirs");
});

test("a part that is no Word file refuses the call and is named by its place", async () => {
  const r = await make({ as: "word", parts: [{ file: RULES, name: "Rules" }, { file: new TextEncoder().encode("%PDF-1.7"), name: "Map" }] });
  expect(r.ok ? [] : r.refused.map((x) => [x.edit, x.code, x.said])).toEqual([[1, "format_not_served", "Map: This is no Word file (.docx)."]]);
});

test("a style based on itself, as some programs write one, is joined as one that stands on none", async () => {
  const round = withStyle(word(para(run("Round and round"), { props: '<w:pStyle w:val="Loop"/>' })), '<w:style w:type="paragraph" w:styleId="Loop"><w:name w:val="Loop"/><w:basedOn w:val="Loop"/><w:rPr><w:b/></w:rPr></w:style>');
  const made = await joined([{ file: RULES, name: "Rules" }, { file: round, name: "Round" }]);
  expect(await texts(made.file)).toContain("[Loop] Round and round");
});

test("a title line takes its note along, and a field that shows the title keeps its words", async () => {
  const file = word(para(marked("Top", 3, run("Hire of boats")) + noteMark(1), { props: TITLE }) + para(run("See ") + field("REF Top", "Hire of boats") + noteMark(2)), { footnotes: { 1: "Of the title.", 2: "Of the text." } });
  const made = await joined([{ file, name: "Hire", title: false }]);
  expect(await texts(made.file)).toEqual(["See Hire of boats[^1]"]);
  expect(partOf(made.file, "/word/footnotes.xml")).not.toContain("Of the title");
});

test("lists come into a file that has none, and two parts keep a style of one name each with its own look", async () => {
  const bare = without(word(para(run("Letter"))), "numbering");
  const odd = (colour: string): Uint8Array => withStyle(word(para(run(colour), { props: '<w:pStyle w:val="Mine"/>' })), `<w:style w:type="paragraph" w:styleId="Mine"><w:name w:val="Mine"/><w:rPr><w:color w:val="${colour}"/></w:rPr></w:style>`);
  const made = await joined([{ file: bare, name: "Letter" }, { file: word(para(run("Tar the hull"), { props: ITEM })), name: "Work" }]);
  expect(await texts(made.file)).toContainEqual(expect.stringMatching(/⟨1[.)]⟩ Tar the hull/u));
  const both = await joined([{ file: odd("FF0000"), name: "Red" }, { file: odd("00FF00"), name: "Green" }], { like: word("") });
  expect(partOf(both.file, "/word/styles.xml")).toMatch(/FF0000[\s\S]*00FF00/u);
});

test("captions count on through the parts of a report with the references to them, and begin again in papers of their own", async () => {
  const caption = (n: number, words: string): string => para(`<w:bookmarkStart w:id="${n}" w:name="_Ref${n}"/>${run("Table ")}${field("SEQ Table \\* ARABIC", "1")}<w:bookmarkEnd w:id="${n}"/>${run(`: ${words}`)}`);
  const part = (words: string): Uint8Array => word(para(run("As ") + field("REF _Ref7 \\h", "Table 1") + run(" shows.")) + caption(7, words));
  const parts = [{ file: part("Meals"), name: "Lunch" }, { file: part("Boats"), name: "Hire" }];
  const numbers = async (more: Partial<WordOfParts>): Promise<string[]> => (await texts((await joined(parts, more)).file)).filter((t) => /Table/u.test(t));
  expect(await numbers({ pageNumbers: "through" })).toEqual(['As ⟦field REF: "Table 1"⟧ shows.', 'Table ⟦field SEQ: "1"⟧: Meals', 'As ⟦field REF: "Table 2"⟧ shows.', 'Table ⟦field SEQ: "2"⟧: Boats']);
  expect(await numbers({})).toEqual(['As ⟦field REF: "Table 1"⟧ shows.', 'Table ⟦field SEQ: "1"⟧: Meals', 'As ⟦field REF: "Table 1"⟧ shows.', 'Table ⟦field SEQ: "1"⟧: Boats']);
  // A list of them shows what it did, which is said.
  const listed = parts.map(({ file, name }) => ({ name, file: word(partOf(file).replace(/^[\s\S]*<w:body>|<w:sectPr[\s\S]*$/gu, "") + para(field(String.raw`TOC \\h \\z \\c "Table"`, "Table 1"))) }));
  expect((await joined(listed, { pageNumbers: "through" })).notes.map((n) => n.code)).toEqual(["caption_list_left"]);
  // Captions in text boxes are not counted here: Word does that, and the answer says so.
  const boxed = { file: word(para(`<w:r><w:pict><w:txbxContent>${caption(8, "Oars")}</w:txbxContent></w:pict></w:r>`)), name: "Oars" };
  expect((await joined([...parts, boxed], { pageNumbers: "through" })).notes).toMatchObject([{ code: "captions_left", said: expect.stringContaining(": Table.") }]);
});
