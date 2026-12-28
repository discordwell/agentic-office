// What two files differ in, told line by line whoever made one of the other.
import { xlsxStarter } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { compare, join, type WordChange } from "./index.ts";
import { changed, compared, named, texts } from "./testing/calls.ts";
import { commented, edited, field, HEADING, ITEM, marked, para, replaced, run, table, tracked, word } from "./testing/word.ts";

const between = async (old: Uint8Array, now: Uint8Array): Promise<readonly WordChange[]> => (await compared(old, now)).changes;
const brief = (changes: readonly WordChange[]): unknown[] => changes.map((c) => [c.kind, c.was, c.now]);
/** A change without what only `change` can say: which edit asked for it. */
const plain = (changes: readonly WordChange[]): unknown[] => changes.map(({ edit: _e, edits: _es, followed: _f, what: _w, ...c }) => c);

/** The start tag as another program writes it, by which a file written anew is known. */
const OTHER = (xml: string): string => xml.replace("<w:document ", '<w:document xmlns:v="urn:schemas-microsoft-com:vml" ');
const HEAD = para(run("Loft rules"), { props: HEADING });
const LINES = ["The loft is swept weekly.", "The needles are kept dry.", "The gate is shut at dusk.", "The tar is kept outside."];
const rules = word(HEAD + LINES.map((l) => para(run(l))).join(""));
const clauses = word(
  para(run("Dues are paid monthly."), { props: ITEM }) +
    para(run("The club keeps a list."), { props: ITEM }) +
    para(marked("_Ref1", 1, run("A berth may not be let.")), { props: ITEM }) +
    para(run("A breach of clause ") + field("REF _Ref1 \\r \\h", "3") + run(" ends the licence.")) +
    table([["Boat", "Berth"], ["Tern", "9"], ["Skiff", "4"]]),
);

test("a file and itself differ in nothing", async () => {
  expect(await between(clauses, clauses)).toEqual([]);
});

test("what change did to a file is what compare finds in it, tracked or not", async () => {
  const at = (words: string): Promise<string> => named(clauses, words);
  const edits = [
    { line: await at("Dues"), text: "- Dues are paid **yearly**." },
    { remove: await at("keeps a list") },
    { after: await at("breach"), text: "The secretary keeps the list." },
    { line: await at("Tern"), text: "| Tern | 11 |" },
    { remove: await at("Skiff") },
  ];
  for (const how of [false, true]) {
    const r = await changed(clauses, edits, { tracked: how });
    expect(r.changes.map((c) => c.kind)).toEqual(["text", "removed", "text", "added", "text", "removed"]);
    expect(plain(await between(clauses, r.file))).toEqual(plain(r.changes));
  }
});

test("a change has one id in both directions", async () => {
  const r = await changed(rules, [
    { line: await named(rules, "swept"), text: "The loft is swept daily." },
    { remove: await named(rules, "gate") },
    { after: await named(rules, "tar is"), text: "The beam is mended in May." },
  ]);
  const [there, back] = [await between(rules, r.file), await between(r.file, rules)];
  expect(back.map((c) => c.id).sort()).toEqual(there.map((c) => c.id).sort());
  expect(back.map((c) => c.kind).sort()).toEqual(["added", "removed", "text"]);
});

test("a line that stands elsewhere is one change, for change and compare alike", async () => {
  const edits = [{ remove: await named(rules, "swept") }, { after: await named(rules, "gate"), text: LINES[0] ?? "" }];
  for (const how of [false, true]) {
    const r = await changed(rules, edits, { tracked: how });
    expect(r.changes).toMatchObject([{ kind: "moved", was: LINES[0], now: LINES[0], edit: 1, after: await named(r.file, "gate") }]);
    expect(r.notes).toEqual([]);
    expect(plain(await between(rules, r.file))).toEqual(plain(r.changes));
    if (!how) continue;
    const back = await changed(r.file, [{ reject: r.changes[0]?.pending ?? "" }]);
    expect(await texts(back.file)).toEqual(await texts(rules));
  }
});

test("a table that stands elsewhere is one change, its rows with it", async () => {
  const [one, two] = [table([["Boat", "Berth"], ["Tern", "9"]]), para(run("The gate is shut at dusk."))];
  const mid = para(run("The needles are kept dry."));
  const r = await between(word(one + mid + two), word(mid + two + one + para("")));
  expect(r.map((c) => c.kind)).toEqual(["moved", "added"]);
});

test("a look that changed under the same words is told in words", async () => {
  const look = (props: string, rPr: string): Uint8Array =>
    word(para(`<w:r>${rPr}<w:t>The gate is shut at dusk.</w:t></w:r>`, { props }) + para(run("The tar is kept outside.")));
  const r = await between(look("", ""), look('<w:spacing w:before="240"/><w:jc w:val="center"/>', "<w:rPr><w:b/></w:rPr>"));
  expect(r).toHaveLength(1);
  expect(r[0]).toMatchObject({ kind: "format", what: "left → centered · space before 0 pt → 12 pt · not bold → bold" });
});

test("comments, the paper and a style are told beside the lines", async () => {
  const lines = (first: string): string => first + para(run("The tar is kept outside."), { props: HEADING });
  const gate = para(commented(1, run("The gate is shut at dusk.")));
  const old = word(lines(gate), { comments: { 1: "At nine in June." } });
  const now = word(lines(gate), { comments: { 1: "At ten in June." } });
  expect(await between(old, now)).toMatchObject([{ kind: "reworded", comment: "cmt:1", was: "At nine in June.", now: "At ten in June.", line: await named(now, "gate") }]);
  const gone = word(lines(para(run("The gate is shut at dusk."))));
  expect(await between(old, gone)).toMatchObject([{ kind: "uncommented", comment: "cmt:1", was: "At nine in June.", now: null, line: await named(gone, "gate") }]);

  const turned = edited(gone, "/word/document.xml", (xml) => xml.replace('w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906"'));
  expect(await between(gone, turned)).toMatchObject([{ kind: "pages", part: "body", line: null, what: "paper 595 × 842 pt → 842 × 595 pt" }]);
  const large = edited(gone, "/word/styles.xml", (xml) => xml.replace(/(w:styleId="Heading1"[^]*?<w:sz w:val=")\d+/u, "$190"));
  expect((await between(gone, large)).map((c) => [c.kind, c.part, c.line, c.now])).toEqual([["style", null, null, "Heading 1: 45 pt"]]);
});

test("a pending change that was accepted or rejected is told as that", async () => {
  const text = (beam: string, loft: string): Uint8Array => word(para(run("The beam is ") + beam + run(".")) + para(run("The loft is swept") + loft + run(".")));
  const old = text(tracked("del", 11, "oiled") + tracked("ins", 12, "tarred"), tracked("ins", 13, " daily"));
  const now = text(run("tarred"), "");
  expect((await between(old, now)).map((c) => [c.kind, c.pending])).toEqual([["accepted", "11"], ["accepted", "12"], ["rejected", "13"]]);
});

test("each of two like words pending in a line is told by its own decision", async () => {
  const text = (...some: readonly string[]): Uint8Array => word(para(run("The tar") + (some[0] ?? "") + run(" the oil") + (some[1] ?? "") + run(" and the rope.")));
  const old = text(tracked("ins", 1, ","), tracked("ins", 2, ","));
  expect((await between(old, text("", run(",")))).map((c) => [c.kind, c.pending])).toEqual([["rejected", "1"], ["accepted", "2"]]);
});

test("a look that a person gives to one line, or to all in the same program, is a change", async () => {
  const lines = (first: string, others: string, kern: string): Uint8Array =>
    word(LINES.map((l, k) => para(`<w:r><w:rPr>${k === 0 ? first : others}${kern}</w:rPr><w:t>${l}</w:t></w:r>`)).join(""));
  const [red, plain] = ['<w:color w:val="FF0000"/>', ""];
  const other = edited(lines(red, plain, '<w:kern w:val="2"/>'), "/word/document.xml", OTHER);
  expect(await between(lines(plain, plain, ""), other)).toMatchObject([{ kind: "format", what: "colour auto → FF0000" }]);
  expect((await between(lines(plain, plain, ""), lines(red, red, ""))).map((c) => c.what)).toEqual(LINES.map(() => "colour auto → FF0000"));
});

test("a comment on other words and a list that starts at another number are changes", async () => {
  const on = (first: boolean): Uint8Array => word((first ? [0, 1] : [1, 0]).map((k) => (k === 0 ? para(commented(1, run(LINES[first ? 0 : 1] ?? ""))) : para(run(LINES[first ? 1 : 0] ?? "")))).sort((a) => (a.includes("loft") ? -1 : 1)).join(""), { comments: { 1: "By hand." } });
  expect(await between(on(true), on(false))).toMatchObject([{ kind: "moved", comment: "cmt:1", what: `on "${LINES[0]}" → on "${LINES[1]}"` }]);
  const items = word(LINES.map((l) => para(run(l), { props: ITEM })).join(""));
  const later = edited(items, "/word/numbering.xml", (xml) => xml.replace(/(<w:start w:val=")1/gu, "$15"));
  expect((await between(items, later)).map((c) => [c.kind, c.what])).toEqual([["format", "number 1. → 5."]]);
});

test("lines that read alike keep their places when one of them goes", async () => {
  const rows = (some: readonly string[]): Uint8Array => word(some.map((l) => para(run(l))).join(""));
  const r = await between(rows(["Yes", "No", "Yes", "No", "Yes"]), rows(["Yes", "No", "No", "Yes"]));
  expect(brief(r)).toEqual([["removed", "Yes", null]]);
});

test("what a program does to every line when it writes the file anew is a note, and one change made there a change", async () => {
  const lines = (first: string, rPr = "", props = ""): Uint8Array =>
    word([first, ...LINES.slice(1)].map((l) => para(`<w:r>${rPr}<w:t>${l}</w:t></w:r>`, { props })).join(""));
  const now = lines("The loft is swept daily.", '<w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif"/><w:kern w:val="2"/></w:rPr>', '<w:spacing w:before="0" w:after="140"/>');
  const r = await compared(lines(LINES[0] ?? ""), edited(now, "/word/document.xml", OTHER));
  expect(brief(r.changes)).toEqual([["text", LINES[0], "[Liberation Serif 11 pt · 7 pt after] The loft is swept daily."]]);
  expect(r.notes).toMatchObject([{ code: "written_anew", line: null }]);
  expect(r.notes[0]?.said).toContain("Liberation Serif");
});

test("a style that a person changed is told where the program that wrote both files wrote every line anew", async () => {
  const by = (file: Uint8Array, root: string): Uint8Array => edited(edited(file, "/docProps/app.xml", () => "<Properties><Application>Loft Writer</Application></Properties>"), "/word/document.xml", (x) => x.replace(/<w:document /u, `<w:document ${root}`));
  const lines = (props: string): Uint8Array => word(LINES.map((l) => para(run(l), { props })).join(""));
  const now = edited(lines('<w:widowControl/>'), "/word/styles.xml", (x) => x.replace(/(w:styleId="Normal"[^]*?)(<\/w:style>)/u, '$1<w:rPr><w:sz w:val="26"/></w:rPr>$2'));
  const r = await compared(by(lines(""), ""), by(now, 'xmlns:q="urn:q" '));
  expect(r.changes).toMatchObject([{ kind: "style", now: "Normal: 13 pt" }]);
});

test("change, compare and join say which lines are called otherwise, and which of them stand elsewhere", async () => {
  const file = word(LINES.map((l) => para(run(l))).join(""));
  const [loft, needles, gate] = [await named(file, "loft"), await named(file, "needles"), await named(file, "gate")];
  const done = await changed(file, [{ line: loft, text: "The loft is swept daily." }, { remove: needles }, { after: gate, text: "The needles are kept in a tin." }]);
  const to = await named(done.file, "loft");
  expect(done.renamed).toEqual([{ from: loft, to }]);
  expect((await compared(file, done.file)).renamed).toEqual(done.renamed);
  expect((await compared(done.file, file)).renamed).toEqual([{ from: to, to: loft }]);
  const r = await join({ base: file, theirs: done.file, now: file }, { author: "Ann Teal" });
  expect(r).toMatchObject({ ok: true, renamed: done.renamed });
});

test("a file that is no Word document is refused by name", async () => {
  expect(await compare(rules, xlsxStarter())).toMatchObject({ ok: false, refused: [{ edit: null, code: "formats_differ" }] });
  expect(await compare(rules, new Uint8Array([1, 2]))).toMatchObject({ ok: false, refused: [{ edit: null, code: "format_not_served" }] });
});

test("two files that differ in the indent of a list alone have the change on each of its lines", async () => {
  const old = word(para(run("The gate is shut.")) + para(run("The keeper pays."), { props: ITEM }) + para(run("Tar is kept outside."), { props: ITEM }));
  const now = replaced(old, "/word/numbering.xml", (xml) => xml.replace(/w:left="\d+"/gu, 'w:left="2880"'));
  const { changes } = await compared(old, now);
  expect(changes.map((c) => [c.kind, c.now, c.what])).toEqual(["- ⟨1.⟩ The keeper pays.", "- ⟨2.⟩ Tar is kept outside."].map((line) => ["format", line, "indent 18 pt → 144 pt"]));
});

test("a level that the style says already, and a new page said by a break or by the look of the next line, are no changes", async () => {
  const head = (props: string): string => para(run("What you pay"), { props: `${HEADING}${props}` });
  const [style, twice] = [word(head("")), word(head('<w:outlineLvl w:val="0"/>'))];
  const [by, look] = [word(para(run("Handed over.") + '<w:r><w:br w:type="page"/></w:r>') + head("")), word(para(run("Handed over.")) + head("<w:pageBreakBefore/>"))];
  for (const [old, now] of [[style, twice], [by, look]] as const) {
    expect((await compared(old, now)).changes).toEqual([]);
    expect((await compared(now, old)).changes).toEqual([]);
  }
  expect((await compared(by, word(para(run("Handed over.")) + head("")))).changes).toHaveLength(1);
});
