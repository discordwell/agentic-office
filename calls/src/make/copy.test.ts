// make, a copy to send: what goes, what stays where that is asked, and that the answer says neither more nor less.
import { DEFAULT_LIMITS, openPackage, packageParts, unreadPart } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { make, read, type CleanCopy, type MadeCopy } from "../index.ts";
import { commented, field, para, partOf, run, table, tracked, word } from "../testing/word.ts";

const NOW = new Date("2027-03-02T09:00:00Z");
async function copied(of: Uint8Array, more: Partial<CleanCopy> = {}): Promise<MadeCopy> {
  const r = await make({ as: "copy", of, changes: "accept", now: NOW, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  expect(unreadPart(of, r.file)).toBeNull();
  return r;
}
const texts = async (file: Uint8Array): Promise<string[]> => {
  const r = await read(file);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.lines.map((l) => l.text);
};
const partsOf = (file: Uint8Array): string[] => {
  const r = openPackage(file, DEFAULT_LIMITS);
  return r.ok ? packageParts(r.doc).map((p) => p.name) : [];
};
const hidden = (text: string): string => `<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const DRAFT = word(para(run("Boats ") + tracked("ins", 5, "and oars") + tracked("del", 6, "only")) + para(commented(1, run("The fee is 27.")) + hidden(" We would take 20.")), { comments: { 1: "Too much?" } });

test("changes are accepted or rejected, comments and hidden words are out, and the answer names each", async () => {
  const made = await copied(DRAFT);
  expect(await texts(made.file)).toEqual(["Boats and oars", "The fee is 27."]);
  expect(partOf(made.file)).not.toMatch(/comment|vanish|w:ins|w:del/u);
  expect(partsOf(made.file)).not.toContain("/word/comments.xml");
  expect(made.took.map((h) => h.kind)).toEqual(["tracked", "comment", "hidden"]);
  expect(made.left).toEqual([]);
  expect((await texts((await copied(DRAFT, { changes: "reject" })).file))[0]).toBe("Boats only");
});

test("what is to be kept is kept, and is said to be left", async () => {
  const made = await copied(DRAFT, { changes: "keep", keep: ["comments", "hidden"] });
  expect(made.took).toEqual([]);
  expect(made.left.map((h) => h.kind)).toEqual(["tracked", "comment", "hidden"]);
  expect(partOf(made.file)).toBe(partOf(DRAFT));
});

test("the names and paths of its makers go, its title stays, and a link to a file on a disk is said to be left", async () => {
  const rels = '<Relationship Id="rIdApp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>';
  const picture = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="1" name="C:\\Users\\ann\\berth.png"/></wp:inline></w:drawing></w:r>`;
  const file = word(para(run("See ") + `<w:hyperlink r:id="rIdL">${run("the fees")}</w:hyperlink>${picture}`), { links: { rIdL: "file:///C:/Users/ann/fees.docx" }, rels, settings: '<w:docVars><w:docVar w:name="Matter" w:val="4711"/></w:docVars>' });
  const made = await copied(file, { author: "Heron Yard" });
  expect(partOf(made.file)).toContain('name="berth.png"');
  expect(partOf(made.file, "/word/settings.xml")).not.toContain("4711");
  expect(partOf(made.file, "/docProps/core.xml")).toMatch(/creator[^>]*>Heron Yard</u);
  expect(made.left.map((h) => h.kind === "path" ? h.path : h.kind === "name" ? h.name : h.kind)).toEqual(["Heron Yard", "Heron Yard", "file:///C:/Users/ann/fees.docx"]);
});

test("a hidden row goes, and an entry of an index in a hidden run stays", async () => {
  const entry = field("XE &quot;Boats&quot;", "").replaceAll("<w:r>", "<w:r><w:rPr><w:vanish/></w:rPr>");
  const rows = table([["Boat"], ["Gig 4"], ["Heron"]]).replace(/<w:tr>(?=(?:(?!<w:tr>).)*Gig 4)/u, "<w:tr><w:trPr><w:hidden/></w:trPr>");
  const made = await copied(word(para(run("Boats") + entry) + rows + para(run("End"))));
  expect(partOf(made.file)).toContain("XE");
  expect((await texts(made.file)).filter((t) => t.startsWith("|"))).toEqual(["| Boat |", "| Heron |"]);
});

test("half a move, a cell put in and a table's old grid are decided with the rest", async () => {
  const by = 'w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"';
  const half = para(run("Gigs ") + `<w:moveFrom w:id="31" ${by}>${run("first")}</w:moveFrom><w:moveTo w:id="32" ${by}>${run("last")}</w:moveTo>`);
  const old = `<w:tcPrChange w:id="42" ${by}><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:cellIns w:id="43" ${by}/></w:tcPr></w:tcPrChange>`;
  const rows = table([["Boat", "Fee"], ["Gig 4", "27"]])
    .replace('<w:tcW w:w="3000" w:type="dxa"/>', `<w:tcW w:w="3000" w:type="dxa"/><w:cellIns w:id="41" ${by}/>${old}`)
    .replace("</w:tblGrid>", '<w:tblGridChange w:id="0"><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid></w:tblGridChange></w:tblGrid>');
  const made = await copied(word(half + rows + para(run("End"))));
  expect(await texts(made.file)).toEqual(expect.arrayContaining(["Gigs last", "| Boat | Fee |"]));
  expect(partOf(made.file)).not.toMatch(/Change|cellIns|moveFrom|moveTo/u);
  expect(made.left).toEqual([]);
});

test("changes that all have one id, as some programs write them, are counted and decided one by one", async () => {
  const by = 'w:id="0" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"';
  const gone = (text: string): string => `<w:del ${by}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
  const made = await copied(word(para(run("One ") + gone("two ") + `<w:ins ${by}>${run("three")}</w:ins>`) + para(run("Four") + gone(" five"))));
  expect(await texts(made.file)).toEqual(["One three", "Four"]);
  expect(made.took).toMatchObject([{ kind: "tracked", count: 3 }]);
});

test("a row that is marked as not hidden stays, and a hidden note, box and its copy for old programs go", async () => {
  const rows = table([["Boat"], ["Gig 4"]]).replaceAll("<w:tr>", '<w:tr><w:trPr><w:hidden w:val="false"/></w:trPr>');
  const inner = `<w:txbxContent>${para(run("Seen ") + hidden("SECRET"))}</w:txbxContent>`;
  const box = `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:drawing><wps:txbx xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${inner}</wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict>${inner}</w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
  const note = '<w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
  const made = await copied(word(rows + para(run("Fees") + note + box), { footnotes: { 1: "SECRET too" } }));
  expect((await texts(made.file)).filter((t) => t.startsWith("|"))).toEqual(["| Boat |", "| Gig 4 |"]);
  expect(partOf(made.file) + partOf(made.file, "/word/footnotes.xml")).not.toContain("SECRET");
  expect(made.took.map((h) => (h.kind === "hidden" ? h.text : h.kind)).toSorted()).toEqual(["SECRET", "SECRET too"]);
});
