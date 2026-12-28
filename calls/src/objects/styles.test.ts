// The paragraph styles of a file as a program reads them, gives them another look, makes new ones and puts lines in them.
import { expect, test } from "vitest";
import { read, type Look, type Style } from "../index.ts";
import { changed, decided, linesOf, named, refused } from "../testing/calls.ts";
import { HEADING, para, partOf, run, table, word } from "../testing/word.ts";

const BOATS = "Boats pay by length.";
const FILE = word(
  para(run("Harbour rules"), { props: HEADING }) + para(run(BOATS)) + para(run("The gate shuts at nine.")) + para(run("Lamps are lit at dusk.")) + table([["Berth", "Fee"]]),
);

async function stylesIn(file: Uint8Array): Promise<Map<string, Style>> {
  const r = await read(file);
  if (!r.ok || r.format !== "word") throw new Error("no Word file");
  return new Map(r.facts.styles.map((s) => [s.style, s]));
}
const lookIn = async (file: Uint8Array, style: string): Promise<Look | undefined> => (await stylesIn(file)).get(style)?.look;

test("read says which styles the paragraphs have, how they look and which line has which", async () => {
  const styles = await stylesIn(FILE);
  expect([...styles.values()].map((s) => [s.style, s.paragraphs, s.basedOn])).toEqual([["Normal", 5, null], ["Heading 1", 1, "Normal"]]);
  expect(styles.get("Heading 1")?.look).toMatchObject({ bold: true, keepWithNext: true, align: "left", border: { sides: "none" }, fill: null });
  expect((await linesOf(FILE)).map((l) => l.style)).toEqual(["Heading 1", "Normal", "Normal", "Normal", null, null]);
});

test("a style's look changes in what is given alone, and the answer names it and the styles that follow", async () => {
  const [was, body] = [await lookIn(FILE, "Heading 1"), await lookIn(FILE, "Normal")];
  const r = await changed(FILE, [{ style: "Heading 1", look: { ...was, size: 21, color: "AA3300" } }], { tracked: true });
  expect(await lookIn(r.file, "Heading 1")).toEqual({ ...was, size: 21, color: "AA3300" });
  expect(await lookIn(r.file, "Normal")).toEqual(body);
  expect(partOf(r.file)).toBe(partOf(FILE));
  expect(r.changes).toHaveLength(1);
  expect(r.changes[0]).toMatchObject({ id: "style:Heading 1", kind: "style", line: null, was: "Heading 1", now: "Heading 1", edit: 0 });
  expect(r.changes[0]?.what).toMatch(/^size \S+ → 21 · colour \S+ → AA3300$/u);
  expect(r.notes.map((n) => n.code)).toEqual(["not_tracked"]);
  const all = await changed(FILE, [{ style: "Normal", look: { left: 18, border: { sides: "left", color: "00AA00" }, fill: "EEEEEE" } }]);
  expect(await lookIn(all.file, "Normal")).toMatchObject({ left: 18, border: { sides: "left", color: "00AA00" }, fill: "EEEEEE" });
  expect(all.changes.map((c) => [c.now, c.edit, c.followed])).toEqual([["Normal", 0, undefined], ["Heading 1", undefined, true]]);
});

test("a new style looks like the one it is based on but for what is given, and the same call's edits may use it", async () => {
  const boats = await named(FILE, BOATS);
  const gate = await named(FILE, "The gate shuts at nine.");
  const r = await changed(FILE, [
    { line: gate, text: "[Side note] The gate shuts at ten." },
    { newStyle: "Side note", like: "Normal", look: { italic: true, left: 36 } },
    { lines: [boats], style: "Side note" },
  ]);
  expect(await lookIn(r.file, "Side note")).toEqual({ ...(await lookIn(FILE, "Normal")), italic: true, left: 36 });
  expect((await linesOf(r.file)).map((l) => l.style)).toEqual(["Heading 1", "Side note", "Side note", "Normal", null, null]);
  expect(r.changes.map((c) => [c.kind, c.edit, c.what])).toEqual([
    ["format", 2, "style Normal → Side note"],
    ["text", 0, "style Normal → Side note"],
    ["style", 1, "based on Normal · italic off → on · left indent 0 → 36"],
  ]);
  expect(r.notes).toEqual([]);
});

test("another style for lines is a tracked change of each, and a rejection gives them their own back", async () => {
  const lines = [await named(FILE, BOATS), await named(FILE, "Lamps are lit at dusk.")];
  const r = await changed(FILE, [{ lines, style: "Heading 1" }], { tracked: true });
  expect(r.changes.map((c) => [c.kind, c.line, c.edit, c.revisions.length])).toEqual(lines.map((l) => ["format", l, 0, 1]));
  const styles = async (file: Uint8Array): Promise<unknown> => (await linesOf(file)).map((l) => l.style);
  expect(await styles(await decided(r.file, "reject"))).toEqual(await styles(FILE));
  expect(await styles(await decided(r.file, "accept"))).toEqual(["Heading 1", "Heading 1", "Normal", "Heading 1", null, null]);
});

test("a line is not told as changed where only the name of its style is left out of its text now", async () => {
  const file = word(["One.", "Two."].map((t) => para(run(t))).join("") + ["Three.", "Four."].map((t) => para(run(t), { props: '<w:pStyle w:val="Quote"/>' })).join(""));
  const r = await changed(file, [{ lines: [await named(file, "One.")], style: "Quote" }]);
  expect(r.changes.map((c) => [c.kind, c.now, c.followed])).toEqual([["format", expect.stringContaining("One."), undefined]]);
});

/** A paragraph style of a file, on Normal unless `more` says otherwise. */
const style = (id: string, name: string, props: string, on = "Normal"): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="${on}"/>${props}</w:style>`;

test("an indent changes alone and leaves the style's others, and what the base has is turned off", async () => {
  const file = word(para(run("One.")), {
    styles:
      style("Hung", "hung note", '<w:pPr><w:ind w:left="720" w:right="300" w:hanging="360"/></w:pPr>') +
      style("Web", "web text", '<w:pPr><w:pageBreakBefore/><w:spacing w:before="100" w:beforeAutospacing="1"/></w:pPr>') +
      style("Sub", "web part", "", "Web"),
  });
  const r = await changed(file, [
    { style: "hung note", look: { left: 50 } },
    { style: "web part", look: { before: 6, pageBreakBefore: false } },
    { newStyle: "Quay", like: "Normal", look: { left: 36 } },
  ]);
  const now = partOf(r.file, "/word/styles.xml");
  expect(now).toContain('<w:ind w:left="1000" w:right="300" w:hanging="360"/>');
  expect(now).toMatch(/w:styleId="Sub">.*?<w:pageBreakBefore w:val="0"\/><w:spacing w:before="120" w:beforeAutospacing="0"\/>/u);
  expect(r.changes.map((c) => [c.now, c.edit, c.what])).toEqual([
    ["hung note", 0, "left indent 36 → 50"],
    ["web part", 1, "space before 14 → 6 · page break before on → off"],
    ["Quay", 2, "based on Normal · left indent 0 → 36"],
  ]);
});

test("each look of a call counts on what the ones before it left, and a new style may be like another new one", async () => {
  const file = word(para(run("One.")) + para(run("Harbour"), { props: '<w:pStyle w:val="Title"/>' }) + para(run("Two.")));
  const title = await lookIn(file, "Title");
  const r = await changed(file, [
    { style: "Normal", look: { bold: true } },
    { style: "Title", look: { ...title, bold: false } },
    { newStyle: "pier note", like: "quay note", look: { italic: true } },
    { newStyle: "quay note", like: "Normal", look: { size: 9 } },
    { style: "quay note", look: { color: "336699" } },
    { lines: [await named(file, "One.")], style: "pier note" },
  ]);
  expect([(await lookIn(r.file, "Normal"))?.bold, (await lookIn(r.file, "Title"))?.bold]).toEqual([true, false]);
  expect(await lookIn(r.file, "pier note")).toMatchObject({ size: 9, color: "336699", italic: true, bold: true });
});

test("a heading style stays as the file defines it, whatever its first line looked like, and its linked half keeps up with it", async () => {
  const half = '<w:style w:type="character" w:customStyle="1" w:styleId="HarbourChar"><w:name w:val="harbour Char"/><w:link w:val="Harbour"/></w:style>';
  const file = word(para('<w:r><w:rPr><w:b/></w:rPr><w:t>The quay</w:t></w:r>') + para(run("End.")), {
    styles: style("Harbour", "harbour", '<w:link w:val="HarbourChar"/><w:rPr><w:color w:val="4F81BD"/></w:rPr>') + half,
  });
  const line = await named(file, "The quay");
  const was = partOf(file, "/word/styles.xml");
  for (const edit of [{ lines: [line], style: "Heading 2" }, { line, text: "## The quay" }]) expect(partOf((await changed(file, [edit])).file, "/word/styles.xml")).toBe(was);
  const r = await changed(file, [{ style: "harbour", look: { color: "AA3300" } }]);
  expect(partOf(r.file, "/word/styles.xml").match(/<w:color w:val="AA3300"\/>/gu)).toHaveLength(2);
});

test("a right-to-left style is read and written as the page shows it", async () => {
  const file = word(para(run("One."), { props: '<w:pStyle w:val="Rtl"/>' }), { styles: style("Rtl", "right to left", '<w:pPr><w:bidi/><w:ind w:left="720"/></w:pPr>') });
  expect(await lookIn(file, "right to left")).toMatchObject({ align: "right", left: 0, right: 36 });
  const r = await changed(file, [{ style: "right to left", look: { align: "left", left: 10 } }]);
  expect(await lookIn(r.file, "right to left")).toMatchObject({ align: "left", left: 10, right: 36 });
  expect(partOf(r.file, "/word/styles.xml")).toContain('<w:jc w:val="right"/>');
});

test("one of Word's own styles that the file lacks takes a look and is told, also where every line has a pending change", async () => {
  const file = (await changed(word(para(run("Only."))), [{ line: await named(word(para(run("Only."))), "Only."), text: "Only one." }], { tracked: true })).file;
  const r = await changed(file, [{ style: "Body Text", look: { size: 12 } }], { tracked: false });
  expect(r.changes.map((c) => [c.kind, c.now, c.edit])).toEqual([["style", "Body Text", 0]]);
  expect(r.changes[0]?.what).toContain("size 11 → 12");
});

test("a refusal says which styles there are, and which edit makes one", async () => {
  const row = (await linesOf(FILE)).find((l) => l.text.includes("Berth"))?.line ?? "";
  const cases = [
    [{ style: "Sidenote", look: { size: 9 } }, "style_unknown", "{ newStyle, like }"],
    [{ newStyle: "heading 1", like: "Normal" }, "style_exists", "{ style, look }"],
    [{ lines: [row], style: "Quote" }, "no_paragraph", "a table's row"],
    [{ style: "Normal", look: { size: "big" } }, "look_unread", "`size`"],
    [{ newStyle: "[Side] note", like: "Normal" }, "name_unread", "bracket"],
  ] as const;
  for (const [edit, code, words] of cases) {
    const r = await refused(FILE, [edit as never]);
    expect(r.refused.map((x) => [x.edit, x.code])).toEqual([[0, code]]);
    expect(r.refused[0]?.said).toContain(words);
  }
});
