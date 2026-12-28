// Lists of contents, lists of captions and captions as a program puts them in, and when a list says that it was left behind.
import { expect, test } from "vitest";
import type { Changed, Edit } from "../index.ts";
import { changed, decided, linesOf, named, pendingIn, refused, texts } from "../testing/calls.ts";
import { png } from "../testing/pictures.ts";
import { field, ITEM, marked, para, partOf, run, table, word } from "../testing/word.ts";

const heading = (words: string, level = 1, more = ""): string => para(words.startsWith("<") ? words : run(words), { props: `<w:pStyle w:val="Heading${level}"/>${more}` });
const RULES = word(
  para(run("Harbour rules")) + heading("Moorings") + para(run("The quay is mended.")) + heading("Fees", 2) + para(run("Boats pay.")) + heading("Gates", 3) + heading("Locks", 4),
);
const BOLD = (words: string): string => `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${words}</w:t></w:r>`;
/** A caption of the file's own kind: centered, its label bold, a stop after its number. */
const caption = (label: string, k: number, words: string): string =>
  para(marked(`_Ref70${k}`, 20 + k, `${BOLD(`${label} `)}${field(`SEQ ${label} \\* ARABIC`, `${k}`)}`) + run(`. ${words}`), { props: '<w:jc w:val="center"/>' });
const FIGURES = word(
  para(run("The quay.")) + caption("Figure", 1, "The quay") + para(run("The crane.")) + caption("Figure", 2, "The crane") + para(run("As ") + field("REF _Ref702 \\h", "Figure 2") + run(" shows.")) + table([["a", "b"]]) + para(run("End.")),
);

const contents = async (file: Uint8Array, before: string, list: Extract<Edit, { contents: object }>["contents"], more = {}): Promise<Changed> =>
  changed(file, [{ before: await named(file, before), contents: list }], more);
/** Each paragraph of the body that shows a part of a list, as its style, its words and "→" for a tab. */
function entries(file: Uint8Array): string[] {
  const paras = partOf(file).match(/<w:p[ >].*?<\/w:p>/gsu) ?? [];
  const listed = paras.filter((p) => /<w:pStyle w:val="(?:TOC|TableofFigures)/u.test(p));
  return listed.map((p) => `${/w:pStyle w:val="([^"]+)"/u.exec(p)?.[1]} ${(p.match(/<w:t[ >][^<]*<|<w:tab\/>/gu) ?? []).map((t) => (t === "<w:tab/>" ? "→" : t.slice(t.indexOf(">") + 1, -1))).join("")}`);
}
const codes = (r: Changed): string[] => r.notes.map((n) => n.code);
const told = (r: Changed): unknown[] => r.changes.map((c) => [c.kind, c.now, c.edit ?? "followed"]);

test("a new list has the headings of its levels as links, a title, and no page number that nobody knows", async () => {
  const r = await contents(RULES, "Moorings", { title: "Contents", levels: 2 });
  expect(entries(r.file)).toEqual(["TOCHeading Contents", "TOC1 Moorings→", "TOC2 Fees→"]);
  expect(entries((await contents(RULES, "Moorings", {})).file)).toEqual(["TOC1 Moorings→", "TOC2 Fees→", "TOC3 Gates→"]);
  const xml = partOf(r.file);
  expect(xml).toMatch(/<w:docPartGallery w:val="Table of Contents"\/>/u);
  expect(xml).toMatch(/w:fldCharType="begin" w:dirty="true"\/><\/w:r><w:r><w:instrText[^>]*> TOC \\o "1-2" \\h \\z \\u </u);
  // Each link and each empty page number leads to the bookmark on its heading.
  const marks = [...xml.matchAll(/<w:bookmarkStart w:id="\d+" w:name="(_Toc\d+)"\/><w:r><w:t[^>]*>([^<]*)/gu)].map((m) => [m[1], m[2]]);
  expect(marks.map((m) => m[1])).toEqual(["Moorings", "Fees"]);
  for (const [name] of marks) for (const code of [`HYPERLINK \\l "${name}"`, `PAGEREF ${name} \\h`]) expect(xml).toContain(code);
  expect(told(r)).toEqual([["added", "⟦table of contents · kept as is⟧", 0]]);
  expect(r.notes.map((n) => [n.code, n.line])).toEqual([["pages_unknown", r.changes[0]?.line]]);
  expect(partOf(r.file, "/word/settings.xml")).toBe(partOf(RULES, "/word/settings.xml"));
});

test("a heading's number stands before its words, with a tab and a stop for it", async () => {
  const file = word(heading("Moorings", 1, ITEM) + heading("Gates", 1, ITEM));
  const r = await contents(file, "Moorings", {});
  expect(entries(r.file)).toEqual(["TOC1 1.→Moorings→", "TOC1 2.→Gates→"]);
  expect(partOf(r.file)).toContain('<w:tabs><w:tab w:val="left" w:pos="440"/><w:tab w:val="right" w:leader="dot" w:pos="9026"/></w:tabs>');
});

test("an entry has the words of a control and a symbol's character, and a note names the heading of one that lacks something", async () => {
  const control = `<w:sdt><w:sdtPr><w:id w:val="78"/><w:text/></w:sdtPr><w:sdtContent>${run("2027")}</w:sdtContent></w:sdt>`;
  const symbol = (font: string, char: string): string => `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`;
  const equation = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=2</m:t></m:r></m:oMath>';
  const file = word([run("Fees ") + control, run("Below 20 ") + symbol("Arial", "00B0") + run("C"), run("Go ") + symbol("Wingdings", "F0E0"), equation, run("Gates")].map((runs) => heading(runs)).join(""));
  const r = await contents(file, "Fees", {});
  expect(entries(r.file)).toEqual(["TOC1 Fees 2027→", "TOC1 Below 20 °C→", "TOC1 Go→", "TOC1 Gates→"]);
  expect(r.notes.map((n) => [n.code, n.line])).toEqual([["entry_short", await named(file, "# Go")], ["entry_short", await named(file, "⟦equation")], ["pages_unknown", r.changes[0]?.line]]);
  expect(r.notes.slice(0, 2).map((n) => /a symbol|no entry for it.*an equation/u.exec(n.said)?.[0])).toEqual(["a symbol", expect.stringContaining("an equation")]);
  // The list shows them all, so a change of another heading alone is what leaves it behind.
  const next = await changed(r.file, [{ after: await named(r.file, "# Gates"), text: "Shut at dusk." }], { onlyAsked: false });
  expect(entries(next.file)).toEqual(entries(r.file));
});

test("a tracked list goes whole when it is rejected, and stays as a direct one does when it is accepted", async () => {
  const r = await contents(RULES, "Moorings", { title: "Contents" }, { tracked: true });
  expect(r.changes).toHaveLength(1);
  expect(codes(r)).toEqual(["pages_unknown", "not_tracked"]);
  const back = await decided(r.file, "reject");
  expect(await texts(back)).toEqual(await texts(RULES));
  expect(partOf(back)).not.toMatch(/<w:sdt>|customXml/u);
  const direct = await contents(RULES, "Moorings", { title: "Contents" });
  expect(partOf(await decided(r.file, "accept"))).toBe(partOf(direct.file));
});

test("the changes of a tracked list, or of its removal, are decided one at a time in any order and leave no half of its field", async () => {
  const given = word(heading("Moorings") + caption("Figure", 1, "The quay") + para(run("End.")));
  const after = await named(given, "End.");
  const both = [{ after, contents: { of: "Figure", title: "Figures" } }, { after, contents: { title: "Contents" } }];
  const direct = (await changed(given, both)).file;
  const lists = (await linesOf(direct)).filter((l) => /⟦field TOC|⟦table of contents/u.test(l.text));
  const removed = lists.map((l) => ({ remove: l.line }));
  // A control right after the list, which no words of it can go on in.
  const held = word(`<w:sdt><w:sdtPr><w:id w:val="80"/></w:sdtPr><w:sdtContent>${para(run("Harbour office"))}</w:sdtContent></w:sdt>${heading("Moorings")}`);
  const first = [{ before: (await linesOf(held))[0]?.line ?? "", contents: {} }];
  const files = [
    { was: held, tracked: (await changed(held, first, { tracked: true })).file, now: (await changed(held, first)).file },
    { was: given, tracked: (await changed(given, both, { tracked: true })).file, now: direct },
    { was: direct, tracked: (await changed(direct, removed, { tracked: true })).file, now: (await changed(direct, removed)).file },
  ];
  for (const { was, tracked, now } of files)
    for (const how of ["reject", "accept"] as const)
      for (const at of [0, -1]) {
        let file = tracked;
        for (let k = 0; k < 40; k++) {
          const id = (await pendingIn(file)).at(at);
          if (id === undefined) break;
          ({ file } = await changed(file, [how === "reject" ? { reject: id } : { accept: id }]));
          let open = 0;
          for (const [, type] of partOf(file).matchAll(/w:fldCharType="(\w+)"/gu)) expect((open += type === "begin" ? 1 : type === "end" ? -1 : 0)).toBeGreaterThanOrEqual(0);
          expect(open).toBe(0);
        }
        expect(await pendingIn(file)).toEqual([]);
        expect(await texts(file)).toEqual(await texts(how === "reject" ? was : now));
      }
});

test("a list after the last line leaves the text a paragraph to end in, which goes with it", async () => {
  const last = [{ after: await named(RULES, "Locks"), contents: {} }];
  expect((await texts((await changed(RULES, last)).file)).slice(-2)).toEqual(["⟦table of contents · kept as is⟧", ""]);
  const back = await decided((await changed(RULES, last, { tracked: true })).file, "reject");
  expect(await texts(back)).toEqual(await texts(RULES));
});

test("a list of the captions with one label has those alone, by the edits of its call too", async () => {
  const line = await named(FIGURES, "The quay.");
  const list = { before: line, contents: { of: "figure", title: "Figures" } };
  const r = await changed(FIGURES, [list, { after: line, caption: "The harbour" }, { after: await named(FIGURES, "table"), caption: "What boats pay" }]);
  expect(entries(r.file)).toEqual(["TOCHeading Figures", ...["1. The harbour", "2. The quay", "3. The crane"].map((x) => `TableofFigures Figure ${x}→`)]);
  expect(partOf(r.file)).toContain(' TOC \\h \\z \\c "Figure" ');
  expect(r.changes.filter((c) => c.edit === 0).map((c) => c.kind)).toEqual(Array(5).fill("added"));
});

test("a file's first caption is Word's own, over a table kept with it, and counts by its label", async () => {
  const file = word(para(run("The quay.")) + table([["a", "b"]]) + para(run("End.")));
  const r = await changed(file, [
    { after: await named(file, "quay"), picture: { file: png(20, 10), alt: "The quay" } },
    { after: await named(file, "quay"), caption: "The quay, H<sub>2</sub>O" },
    { before: await named(file, "table"), caption: "What boats pay" },
    { after: await named(file, "End"), caption: "The gate", label: "Map" },
  ]);
  expect((await texts(r.file)).filter((t) => !t.startsWith("|"))).toEqual([
    "The quay.",
    '⟦picture "Picture 1", alt text "The quay"⟧',
    '[Caption] Figure ⟦field SEQ: "1"⟧: The quay, H<sub>2</sub>O',
    '[Caption · keep with next] Table ⟦field SEQ: "1"⟧: What boats pay',
    expect.stringContaining("⟦table"),
    "End.",
    '[Caption] Map ⟦field SEQ: "1"⟧: The gate',
  ]);
  expect(r.changes.map((c) => c.edit)).toEqual([0, 1, 2, 3]);
});

test("a new caption looks as the file's own, and those after it and the references to them count on", async () => {
  const edits = [{ after: await named(FIGURES, "The quay."), caption: "The harbour" }];
  const r = await changed(FIGURES, edits);
  expect(told(r)).toEqual([
    ["added", '[centered] **Figure** ⟦field SEQ: "1"⟧. The harbour', 0],
    ["text", '[centered] **Figure** ⟦field SEQ: "2"⟧. The quay', "followed"],
    ["text", '[centered] **Figure** ⟦field SEQ: "3"⟧. The crane', "followed"],
    ["text", 'As ⟦field REF: "Figure 3"⟧ shows.', "followed"],
  ]);
  const back = await decided((await changed(FIGURES, edits, { tracked: true })).file, "reject");
  expect(await texts(back)).toEqual(await texts(FIGURES));
});

test("a caption beside pending ones takes their shape and counts as they read once accepted", async () => {
  const chapter = (of: number, k: number, words: string): string =>
    para(`${BOLD("Figure ")}${field("STYLEREF 1 \\s", `${of}`)}${run("-")}${field("SEQ Figure \\* ARABIC \\s 1", `${k}`)}${run(` ${words}`)}`, { props: '<w:jc w:val="center"/>' });
  const chapters = word(para(run("Start")) + heading("Moorings", 1, ITEM) + chapter(1, 1, "The quay") + heading("Gates", 1, ITEM) + chapter(2, 1, "The lock") + para(run("End.")));
  const same = async (file: Uint8Array, edits: readonly Edit[]): Promise<string[]> => {
    const accepted = await decided((await changed(file, edits, { tracked: true })).file, "accept");
    expect(partOf(accepted)).toBe(partOf((await changed(file, edits)).file));
    return (await texts(accepted)).filter((t) => t.includes("SEQ"));
  };
  expect(await same(FIGURES, [{ remove: await named(FIGURES, "⟧. The quay") }, { after: await named(FIGURES, "End."), caption: "The gate" }])).toEqual([
    '[centered] **Figure** ⟦field SEQ: "1"⟧. The crane',
    '[centered] **Figure** ⟦field SEQ: "2"⟧. The gate',
  ]);
  expect((await same(chapters, [{ after: await named(chapters, "Start"), text: "# Berths" }, { after: await named(chapters, "End."), caption: "The gate" }])).at(-1)).toBe(
    '[centered] **Figure** ⟦field STYLEREF: "3"⟧-⟦field SEQ: "2"⟧ The gate',
  );
  // In a second call, where each of the file's own is pending for its number.
  const { file } = await changed(FIGURES, [{ after: await named(FIGURES, "The quay."), caption: "The harbour" }], { tracked: true });
  const next = await changed(file, [{ after: await named(file, "End."), caption: "The gate" }], { tracked: true });
  expect(told(next)).toEqual([["added", '[centered] **Figure** ⟦field SEQ: "4"⟧. The gate', 0]]);
});

test("a caption with no label asked has that of what it stands beside, as the file's captions of such things name it", async () => {
  const picture = para( '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:9pt;height:9pt"/></w:pict></w:r>');
  const boats = table([["a", "b"]]);
  const of = async (body: string, where: "before" | "after", words: string): Promise<string | undefined> => {
    const file = word(body + para(run("End.")));
    const line = await named(file, words);
    const r = await changed(file, [where === "before" ? { before: line, caption: "New" } : { after: line, caption: "New" }]);
    return /(\p{L}+)\*{0,2} ⟦field SEQ/u.exec(r.changes.find((c) => c.edit === 0)?.now ?? "")?.[1];
  };
  // The figure's caption stands right over the table, and the table's own a line away from it.
  expect(await of(picture + caption("Figure", 1, "The quay") + boats, "before", "⟦table")).toBe("Table");
  expect(await of(caption("Table", 1, "Fees") + para(run("in EUR")) + boats + para(run("The quay.")) + picture, "after", "⟦picture")).toBe("Figure");
  expect(await of(caption("Equation", 1, "Length") + picture, "after", "⟦picture")).toBe("Figure");
  expect(await of(caption("Tabelle", 1, "Fees") + para(run("in EUR")) + boats, "after", "⟦table")).toBe("Tabelle");
  expect(await of(picture + caption("Exhibit", 1, "The quay") + para(run("The crane.")) + picture, "before", "End.")).toBe("Exhibit");
});

test("a counted caption says which of the file's with its label are typed, and those put in anew count with it", async () => {
  const typed = (words: string): string => para(run(words), { props: '<w:jc w:val="center"/>' });
  const file = word(para(run("The quay.")) + typed("Abbildung 1: The quay") + para(run("Abbildung 2 shows the crane.")) + typed("Abbildung 2: The crane") + typed("Tabelle 1: Fees") + para(run("End.")));
  const lines = [await named(file, "1: The quay"), await named(file, "2: The crane")];
  const first = { after: await named(file, "The quay."), caption: "The harbour" };
  const r = await changed(file, [first]);
  expect(r.changes[0]?.now).toBe('[Caption] Abbildung ⟦field SEQ: "1"⟧: The harbour');
  expect(r.notes.map((n) => [n.code, n.line, lines.map((l) => n.said.includes(l)), n.said.includes("has 2 ")])).toEqual([["captions_typed", r.changes[0]?.line, [true, true], true]]);
  const anew = lines.flatMap((line, k): Edit[] => [{ remove: line }, { after: line, caption: ["The quay", "The crane"][k] ?? "", label: "Abbildung" }]);
  const all = await changed(file, [first, ...anew]);
  expect((await texts(all.file)).filter((t) => t.includes("SEQ")).map((t) => t.replace(/^.*SEQ: /u, ""))).toEqual(['"1"⟧: The harbour', '"2"⟧: The quay', '"3"⟧: The crane']);
  expect(codes(all)).toEqual([]);
});

test("a caption holds a link, and after a paragraph that ends a section its change is its own line's alone", async () => {
  const ends = para(run("The quay."), { props: '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>' });
  const file = word(ends + para(run("End.")));
  const r = await changed(file, [{ after: await named(file, "quay"), caption: "See [the rules](https://example.org/rules)" }], { tracked: true });
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["added", 0]]);
  expect(r.changes[0]?.now).toContain("[the rules](https://example.org/rules)");
  expect((await texts(await decided(r.file, "reject"))).filter((t) => !t.includes("⟦section break"))).toEqual(["The quay.", "End."]);
});

test("new lines, captions and lists at one place stand in the order of the edits, and a list has a heading made with it", async () => {
  const after = await named(RULES, "Harbour rules");
  const r = await changed(RULES, [{ after, text: "One." }, { after, contents: { levels: 1 } }, { after, text: "# Two" }, { after, caption: "Three" }]);
  expect((await texts(r.file)).slice(0, 6)).toEqual(["Harbour rules", "One.", "⟦table of contents · kept as is⟧", "# Two", '[Caption] Figure ⟦field SEQ: "1"⟧: Three', "# Moorings"]);
  expect(entries(r.file)).toEqual(["TOC1 Two→", "TOC1 Moorings→"]);
});

test("a list says that it was left behind only where it takes in what changed", async () => {
  const { file } = await contents(RULES, "Moorings", { levels: 2 });
  const { file: figures } = await contents(FIGURES, "The quay.", { of: "Figure" });
  const left = async (given: Uint8Array, line: string, edit: (line: string) => Edit): Promise<string[]> => codes(await changed(given, [edit(await named(given, line))]));
  const as = (text: string) => (line: string): Edit => ({ line, text });
  expect(await left(file, "# Moorings", as("# Berths"))).toEqual(["contents_left"]);
  expect(await left(file, "## Fees", (remove) => ({ remove }))).toEqual(["contents_left"]);
  expect(await left(file, "Boats pay", (after) => ({ after, text: "# Penalties" }))).toEqual(["contents_left"]);
  // Deeper than the list goes, words of the text, a look that leaves the entry as it reads.
  expect(await left(file, "### Gates", as("### Doors"))).toEqual([]);
  expect(await left(file, "Boats pay", as("Boats pay by length."))).toEqual([]);
  expect(await left(file, "# Moorings", as("# *Moorings*"))).toEqual([]);
  const crane = (text: string) => as(`[centered] **Figure** ⟦field SEQ: "2"⟧. ${text}`);
  expect(await left(figures, "⟧. The crane", crane("The old crane"))).toEqual(["contents_left"]);
  expect(await left(figures, "The crane.", as("# The crane"))).toEqual([]);
  const shown = (await linesOf(file)).find((l) => l.text.startsWith("⟦table of contents"))?.line;
  const r = await changed(file, [{ line: await named(file, "# Moorings"), text: "# Berths" }]);
  expect(r.notes.map((n) => n.line)).toEqual([shown]);
});

test("with onlyAsked false a list made before is brought up to date, and still shows no page it does not know", async () => {
  const { file } = await contents(RULES, "Moorings", { levels: 2 });
  const edits = [{ line: await named(file, "# Moorings"), text: "# Berths" }, { after: await named(file, "Boats pay"), text: "# Penalties" }];
  const r = await changed(file, edits, { onlyAsked: false });
  expect(entries(r.file)).toEqual(["TOC1 Berths→", "TOC2 Fees→", "TOC1 Penalties→"]);
  expect(codes(r)).toEqual([]);
  expect(told(r)).toEqual([["format", "⟦table of contents · kept as is⟧", "followed"], ["text", "# Berths", 0], ["added", "# Penalties", 1]]);
  const other = await changed(file, [{ after: await named(file, "Boats pay"), text: "By length." }], { onlyAsked: false });
  expect(told(other)).toEqual([["added", "By length.", 0]]);
});

/** A list of the headings with an instruction, its entry typed, in a control that a bookmark goes out of, or in a table's cell. */
const MADE = (instr: string, cell = false): string => {
  const [begin = "", end = ""] = field(instr, "|").split(/<w:r><w:t[^>]*>\|<\/w:t><\/w:r>/u);
  const lines = `${para(`${begin}${run("Moorings")}`)}${para(end)}`;
  return cell
    ? `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${lines}</w:tc></w:tr></w:tbl>`
    : `<w:sdt><w:sdtPr><w:id w:val="79"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent><w:bookmarkStart w:id="90" w:name="Top"/>${lines}</w:sdtContent></w:sdt><w:bookmarkEnd w:id="90"/>`;
};

test("a list that ao does not bring up to date says why where another is asked, and goes for a new one in the same call", async () => {
  const file = word(MADE('TOC \\o "1-3" \\f x') + heading("Moorings") + para(run("End.")));
  const list = await named(file, "⟦table of contents");
  const edit = { before: await named(file, "# Moorings"), contents: {} };
  const [no] = (await refused(file, [edit])).refused;
  expect(no?.code).toBe("contents_exist");
  expect(no?.said).toMatch(/its \\f switch/u);
  expect(no?.said).not.toContain("onlyAsked");
  expect(no?.said).toContain(`{ remove: "${list}" }`);
  for (const tracked of [false, true]) expect(entries((await changed(file, [{ remove: list }, edit], { tracked })).file)).toEqual(["TOC1 Moorings→"]);
});

test("a list in a table's cell is one the file has, by its row's line", async () => {
  const file = word(MADE('TOC \\o "1-3"', true) + heading("Moorings") + para(run("End.")));
  const row = await named(file, "| ");
  const [no] = (await refused(file, [{ before: await named(file, "# Moorings"), contents: {} }])).refused;
  expect([no?.code, no?.said.includes(row), no?.said.includes("it stands in a table")]).toEqual(["contents_exist", true, true]);
  const r = await changed(file, [{ line: await named(file, "# Moorings"), text: "# Berths" }]);
  expect(r.notes.map((n) => [n.code, n.line])).toEqual([["contents_left", row]]);
});

test("the names a list and a caption take are free ones: a style's where another has it, and a heading's bookmark whatever its case", async () => {
  const other = (id: string): string => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="My ${id}"/></w:style>`;
  const file = word(heading("Moorings") + para(marked("_toc200000001", 5, run("Gates")), { props: '<w:pStyle w:val="Heading1"/>' }) + para(run("End.")), { styles: other("TOC1") + other("Caption") });
  const r = await changed(file, [{ before: await named(file, "Moorings"), contents: {} }, { after: await named(file, "End."), caption: "The gate" }]);
  const ids = [...partOf(r.file, "/word/styles.xml").matchAll(/w:styleId="([^"]+)"/gu)].map((m) => m[1]);
  expect(new Set(ids).size).toBe(ids.length);
  expect((await texts(r.file)).at(-1)).toBe('[Caption] Figure ⟦field SEQ: "1"⟧: The gate');
  const names = [...partOf(r.file).matchAll(/w:bookmarkStart [^>]*w:name="([^"]+)"/gu)].map((m) => m[1]?.toLowerCase());
  expect(names).toEqual(["_toc200000002", "_toc200000001"]);
});

test("a list or caption that cannot be made is refused by its edit, with what would work", async () => {
  const one = async (file: Uint8Array, line: string, more: object): Promise<string> => {
    const r = await refused(file, [{ before: await named(file, line), ...more } as unknown as Edit]);
    return r.refused.map((x) => `${x.edit} ${x.code}`).join();
  };
  const PLAIN = word(para(run("The quay.")) + table([["a", "b"]]) + para(run("End.")), { header: para(run("Harbour office")) });
  expect(await one(PLAIN, "End", { contents: {} })).toBe("0 no_heading");
  expect(await one(PLAIN, "End", { contents: { of: "Figure" } })).toBe("0 no_caption");
  expect(await one(PLAIN, "Harbour office", { contents: {} })).toBe("0 no_contents_here");
  expect(await one(PLAIN, "Harbour office", { caption: "The office" })).toBe("0 no_caption_here");
  expect(await one(PLAIN, "End", { contents: { levels: 12 } })).toBe("0 edit_unread");
  expect(await one(PLAIN, "End", { caption: "# The quay" })).toBe("0 not_words");
  expect(await one(PLAIN, "End", { caption: "   " })).toBe("0 text_empty");
  const { file } = await contents(RULES, "Moorings", {});
  const twice = await refused(file, [{ before: await named(file, "Moorings"), contents: { levels: 1 } }]);
  expect(twice.refused.map((x) => x.code)).toEqual(["contents_exist"]);
  expect(twice.refused[0]?.said).toContain((await linesOf(file)).find((l) => l.text.startsWith("⟦table of contents"))?.line);
});
