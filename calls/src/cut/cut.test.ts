// Some lines of a Word file as a small one: they read as in the long file, with their numbers, notes, comments, tracked
// changes, tables and paper, and `places` says where each stands there.
import { DEFAULT_LIMITS, openPackage, packageParts } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { cut, forget, type Cut, type WordLine } from "../index.ts";
import { joined } from "../testing/cuts.ts";
import { linesOf, named, reading, texts } from "../testing/calls.ts";
import { commented, control, field, HEADING, ITEM, link, noteMark, para, partOf, replaced, run, table, tracked, word } from "../testing/word.ts";

async function cutOf(file: Uint8Array, ...words: string[]): Promise<Cut> {
  const r = await cut(file, await Promise.all(words.map((w) => named(file, w))));
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r;
}
const partsOf = (file: Uint8Array): string[] => {
  const r = openPackage(file, DEFAULT_LIMITS);
  return r.ok ? packageParts(r.doc).map((p) => p.name) : [];
};
/** Every line that a cut has of the long file, as the long file has it and as the cut does. */
async function pairs(file: Uint8Array, { file: small, places }: Cut): Promise<[WordLine, WordLine][]> {
  const [long, own] = [await linesOf(file), await linesOf(small)];
  return places.blocks.flatMap((p) =>
    long.flatMap((l): [WordLine, WordLine][] => {
      const there = own.find((x) => x.partName === p.partName && x.at === p.cutAt + l.at - p.at && x.text.startsWith("|") === l.text.startsWith("|"));
      return l.partName !== p.partName || l.at < p.at || l.at >= p.at + p.count || there === undefined ? [] : [[l, there]];
    }),
  );
}

const rules = word(
  para(run("Loft rules"), { props: HEADING }) +
    para(run("The loft is swept weekly."), { id: "1A2B3C4D" }) +
    ["Dues are paid monthly.", "The club keeps a list.", "A berth may not be let.", "Guests sign the book.", "Keys are handed back."]
      .map((t) => para(run(t), { props: ITEM }))
      .join("") +
    para(run("The gate is shut at dusk, see ") + link("rIdMap", run("the map")) + run(".")) +
    table([["Berth", "Length"], ["Tern", "9 m"], ["Heron", "7 m"]]) +
    para(run("The beam is tarred ") + link("rIdTar", run("in May")) + run(".")),
  { links: { rIdMap: "https://example.org/map", rIdTar: "https://example.org/tar" }, header: para(run("Heron Rowers")) },
);

test("a few lines come out as a small file that reads as they do, and places says where each stands", async () => {
  const small = await cutOf(rules, "swept", "gate is shut");
  expect(await texts(small.file)).toEqual(["The loft is swept weekly.", "The gate is shut at dusk, see [the map](https://example.org/map)."]);
  expect((await linesOf(small.file))[0]?.para).toBe("1A2B3C4D");
  expect(small.places.blocks).toEqual([
    { partName: "/word/document.xml", at: 1, cutAt: 0, count: 1 },
    { partName: "/word/document.xml", at: 7, cutAt: 1, count: 1 },
  ]);
  expect(small.notes).toEqual([]);
  // What no line of it needs stays behind: another line's link, the header.
  expect(partOf(small.file, "/word/_rels/document.xml.rels")).not.toContain("example.org/tar");
  expect(partsOf(small.file)).not.toContain("/word/header1.xml");
  expect(small.file.length).toBeLessThan(rules.length);
});

test("a line is asked for by its name, by Word's id of its paragraph or by the paragraph's number, and the cut is the same", async () => {
  const by = async (...lines: Parameters<typeof cut>[1]): Promise<Cut> => {
    const r = await cut(rules, lines);
    if (!r.ok) throw new Error(JSON.stringify(r.refused));
    return r;
  };
  const main = "/word/document.xml";
  const named_ = await cutOf(rules, "swept", "Tern |");
  for (const lines of [[{ partName: main, para: "1a2b3c4d" }, { partName: main, at: 10 }], [{ para: "1A2B3C4D" }, { at: 11 }], [await named(rules, "swept"), { at: 10 }]])
    expect(Buffer.compare((await by(...lines)).file, named_.file)).toBe(0);
  expect(await texts((await by({ partName: "/word/header1.xml", at: 0 })).file)).toContainEqual(expect.stringContaining("Heron Rowers"));
  const twice = word(para(run("One."), { id: "1A2B3C4D" }) + para(run("Two."), { id: "1A2B3C4D" }));
  const refused = async (file: Uint8Array, line: unknown): Promise<unknown> => {
    const r = await cut(file, [{ at: 0 }, line as { at: number }]);
    return r.ok ? r.places : r.refused.map((x) => [x.edit, x.code]);
  };
  expect(await refused(rules, { at: 99 })).toEqual([[1, "line_unknown"]]);
  expect(await refused(rules, { para: "0BADF00D" })).toEqual([[1, "line_unknown"]]);
  expect(await refused(rules, { partName: "/word/none.xml", at: 0 })).toEqual([[1, "line_unknown"]]);
  expect(await refused(twice, { para: "1A2B3C4D" })).toEqual([[1, "para_twice"]]);
  for (const line of [{ at: -1 }, { at: "3" }, { para: 7 }, {}, null, 7]) expect(await refused(rules, line)).toEqual([[1, "line_unread"]]);
});

test("items keep the numbers they have in the long file, also after a gap, and places names the list each new one is of", async () => {
  const gap = await cutOf(rules, "club keeps", "berth may not", "Keys are");
  expect((await texts(gap.file)).slice(0, 3)).toEqual([
    expect.stringMatching(/⟨2\.⟩ The club keeps a list\.$/u),
    expect.stringMatching(/⟨3\.⟩ A berth may not be let\.$/u),
    expect.stringMatching(/⟨5\.⟩ Keys are handed back\.$/u),
  ]);
  expect(gap.places.lists).toEqual([{ list: expect.any(Number), of: 2 }]);
  // Lines that follow each other keep their list.
  const beside = await cutOf(rules, "club keeps", "berth may not");
  expect(beside.places.lists).toEqual([]);
  expect(partOf(beside.file)).toContain('<w:numId w:val="2"/>');
});

test("a row brings its whole table, and a file ends with a paragraph", async () => {
  for (const words of ["Heron |", "⟦table"]) {
    const some = await cutOf(rules, words);
    expect(await texts(some.file)).toEqual([expect.stringContaining("⟦table · 3 rows × 2 columns"), "| Berth | Length |", "| Tern | 9 m |", "| Heron | 7 m |", ""]);
    expect(some.places.blocks).toEqual([{ partName: "/word/document.xml", at: 8, cutAt: 0, count: 6 }]);
  }
});

test("notes, comments with their answers and tracked changes come with their lines, and a struck paragraph with the next line", async () => {
  const struck = '<w:p><w:pPr><w:rPr><w:del w:id="21" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"/></w:rPr></w:pPr>' + tracked("del", 22, "The tar is kept inside.") + "</w:p>";
  const file = word(
    para(run("Rent is due in May.") + noteMark(1)) +
      struck +
      para(run("The beam is ") + tracked("del", 11, "oiled") + tracked("ins", 12, "tarred") + run(".") + noteMark(2)) +
      para(commented(3, run("The gate is shut."))) +
      para(commented(4, run("The needles are kept dry."))),
    { footnotes: { 1: "By noon.", 2: "In spring." }, comments: { 3: "By whom?", 4: "Which ones?" } },
  );
  const small = await cutOf(file, "beam", "gate");
  const all = await linesOf(small.file);
  expect(all.map((l) => l.text)).toEqual(["The beam is tarred.[^1]", "The gate is shut.", "[^1]: In spring."]);
  expect(all[0]?.pending.map((p) => p.id)).toEqual((await linesOf(file)).find((l) => l.text.includes("beam"))?.pending.map((p) => p.id));
  expect(partOf(small.file)).toContain('<w:numStart w:val="2"/>');
  expect(partOf(small.file, "/word/comments.xml")).toContain("By whom?");
  expect(partOf(small.file, "/word/comments.xml")).not.toContain("Which ones?");
  expect(partOf(small.file, "/word/footnotes.xml")).not.toContain("By noon.");
  // A note asked for by its own line brings the line its mark is on.
  expect(await texts((await cutOf(file, "By noon")).file)).toEqual(["Rent is due in May.[^1]", "[^1]: By noon."]);
});

test("each line has the paper of its section, and a line of a header stands in that header", async () => {
  const wide = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
  const file = word(para(run("The plan of the berths.")) + para(run("Berths in use.")) + para("", { props: wide }) + para(run("The beam is tarred.")), { header: para(run("Heron Rowers")) + para(run("Loft rules")) });
  const both = await reading((await cutOf(file, "plan", "beam")).file);
  expect(both.facts.sections.map((s) => [s.width, s.margins.top])).toEqual([[841.9, 36], [595.3, 72]]);
  expect((await cutOf(file, "beam")).places.sections).toEqual([1]);
  expect((await reading((await cutOf(file, "plan")).file)).facts.sections.map((s) => s.width)).toEqual([841.9]);
  const head = await cutOf(file, "Loft rules");
  expect((await linesOf(head.file)).filter((l) => l.part === "header").map((l) => l.text)).toEqual([expect.stringMatching(/Loft rules$/u)]);
  expect(head.places.blocks).toMatchObject([{ partName: "/word/header1.xml", at: 1, cutAt: 0 }]);
});

test("a line inside a field that runs over many reads as it does there", async () => {
  const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const file = word(
    para(char("begin") + '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>' + char("separate") + run("Dues 1")) +
      para(run("Keys 2")) +
      para(run("Guests 3") + char("end")) +
      para(run("Clause ") + field("REF _Ref1 \\r", "3") + run(" binds all.")),
  );
  for (const words of ["Dues 1", "Keys 2", "Guests 3"]) {
    const some = await pairs(file, await cutOf(file, words));
    expect(some.map(([long, own]) => own.text)).toEqual(some.map(([long]) => long.text));
    expect(some).toHaveLength(1);
  }
});

test("a field tied to data brings its data, and a line without one brings none", async () => {
  const id = "{0A1B2C3D-0000-4000-8000-000000000001}";
  const tied = `<w:dataBinding w:xpath="/lease[1]/tenant[1]" w:storeItemID="${id}"/>`;
  const file = word(para(run("Tenant: ") + control(1, run("Bo Lind"), { title: "Tenant", props: tied })) + para(run("The loft is swept.")), { data: { id, xml: "<lease><tenant>Bo Lind</tenant></lease>" } });
  expect(partsOf((await cutOf(file, "Tenant")).file)).toContain("/customXml/item1.xml");
  expect(partsOf((await cutOf(file, "loft")).file)).not.toContain("/customXml/item1.xml");
});

test("a comment, a bookmark and a note's comment that run past a line come with it", async () => {
  const mark = '<w:r><w:commentReference w:id="3"/></w:r>';
  const file = word(
    para(`<w:commentRangeStart w:id="3"/><w:bookmarkStart w:id="7" w:name="Dues"/>${run("Dues are paid.")}`) +
      para(run("Keys are handed back.")) +
      para(`${run("Guests sign.")}<w:commentRangeEnd w:id="3"/>${mark}<w:bookmarkEnd w:id="7"/>`) +
      para(run("The gate is shut.") + noteMark(1)),
    { comments: { 3: "By whom?" }, footnotes: { 1: "At dusk." } },
  );
  for (const words of ["Dues", "Keys", "Guests"]) {
    const xml = partOf((await cutOf(file, words)).file);
    for (const one of ['<w:commentRangeStart w:id="3"/>', '<w:commentRangeEnd w:id="3"/>', '<w:commentReference w:id="3"/>', '<w:bookmarkStart w:id="7" w:name="Dues"/>', '<w:bookmarkEnd w:id="7"/>'])
      expect(xml.split(one)).toHaveLength(2);
  }
  expect(partOf((await cutOf(file, "gate")).file)).not.toContain("bookmarkStart");
  const noted = word(para(run("The gate is shut.") + noteMark(1)), { comments: { 3: "By whom?" }, footnotes: { 1: "At dusk." } });
  const within = replaced(noted, "/word/footnotes.xml", (xml) => xml.replace(run(" At dusk."), commented(3, run(" At dusk."))));
  expect(partOf((await cutOf(within, "gate")).file, "/word/comments.xml")).toContain("By whom?");
});

test("a note's number is the one a reader sees, and a list in a note keeps its own", async () => {
  const listed = para(run("Rent is due.") + noteMark(1).replace("<w:footnoteReference ", '<w:footnoteReference w:customMarkFollows="1" ') + run("*")) + para(run("Keys are due.") + noteMark(2)) + para(run("Boats are due.") + noteMark(3)) + para(run("The first.") , { props: ITEM }) + para(run("The second."), { props: ITEM });
  const file = replaced(word(listed, { footnotes: { 1: "Own mark.", 2: "At noon.", 3: "In May." } }), "/word/footnotes.xml", (xml) => xml.replace("</w:footnote></w:footnotes>", `${para(run("In a note."), { props: ITEM })}</w:footnote></w:footnotes>`));
  // The first note has a mark of its own, so the third is the second that counts.
  const small = await cutOf(file, "Boats", "second");
  expect(partOf(small.file)).toContain('<w:numStart w:val="2"/>');
  expect((await texts(small.file))[1]).toMatch(/⟨2\.⟩ The second\.$/u);
  const [own] = small.places.lists;
  expect(own?.of).toBe(2);
  expect(partOf(small.file, "/word/footnotes.xml")).toContain(`<w:numId w:val="${own?.list}"/>`);
});

test("nothing is added between controls, and after a paragraph that ends a section no page", async () => {
  const held = [1, 2].map((id) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${para(run(`Clause ${id}.`))}${para(run(`More of ${id}.`))}</w:sdtContent></w:sdt>`).join("");
  const wide = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
  const file = word(held + para(run("The last of the wide pages."), { props: wide }) + para(run("The beam is tarred.")));
  const controls = (await linesOf(file)).filter((l) => l.text.includes("control")).map((l) => l.line);
  const small = await cut(file, controls);
  if (!small.ok) throw new Error(small.refused[0]?.said);
  expect(partOf(small.file).split("<w:p>")).toHaveLength(5);
  expect((await reading((await cutOf(file, "The last of")).file)).facts.sections.at(-1)?.start).toBe("continuous");
});

test("a name that is no line's is refused by its place in the list, and so is an empty list", async () => {
  const line = await named(rules, "swept");
  expect(await cut(rules, [line, "zzzzzz"])).toMatchObject({ ok: false, refused: [{ edit: 1, code: "line_unknown" }] });
  expect(await cut(rules, [])).toMatchObject({ ok: false, refused: [{ edit: null, code: "lines_missing" }] });
});

test("a cut of a file that nobody has opened is the cut of the file opened, whatever numbers, notes, marks and fields stand before its lines", async () => {
  const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const ends = '<w:sectPr><w:pgSz w:w="8000" w:h="9000"/></w:sectPr>';
  const file = word(
    para(run("Loft rules") + noteMark(1), { props: HEADING }) +
      para(`${mark("begin")}<w:r><w:instrText> TOC </w:instrText></w:r>${mark("separate")}${run("Dues 1")}`) +
      para(run("Keys 2")) +
      para(run("Gates 3") + mark("end")) +
      ["Dues are paid.", "The club keeps a list."].map((t) => para(run(t), { props: ITEM })).join("") +
      para(tracked("del", 41, "Oars are lent."), { props: `${ITEM}<w:rPr><w:del w:id="42" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"/></w:rPr>` }) +
      para(`<w:commentRangeStart w:id="1"/>${run("Guests sign.")}`, { props: ITEM }) +
      Array.from({ length: 30 }, (_, k) => para(run(`Berth ${k}.`), k % 3 === 0 ? { props: ITEM } : {})).join("") +
      para(run("Keys go back.") + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>', { props: ITEM }) +
      para(run("The end of a part."), { props: ends }) +
      table([["Berth", "Length"], ["Tern", "9 m"]]) +
      para(run("The gate is shut.") + noteMark(2), { props: ITEM, id: "1A2B3C4D" }) +
      para(run("The beam is tarred.")),
    { comments: { 1: "On all of it." }, footnotes: { 1: "Since May.", 2: "At dusk." }, header: para(run("Heron Rowers")) },
  );
  const count = partOf(file).match(/<w:p[ >]/gu)?.length ?? 0;
  const asked = [...Array.from({ length: count }, (_, at) => [{ at }]), [{ at: 4 }, { at: 20 }, { at: count - 2 }], [{ para: "1A2B3C4D" }]];
  const cuts = async (open: boolean): Promise<unknown[]> => {
    const out: unknown[] = [];
    for (const lines of asked) {
      forget();
      if (open) await linesOf(file);
      const r = await cut(file, lines);
      out.push(r.ok ? { places: r.places, notes: r.notes, file: Buffer.from(r.file).toString("base64") } : r);
    }
    return out;
  };
  expect(await cuts(false)).toEqual(await cuts(true));
});

test("a cut has the styles that are asked for, by name or by id, opened before or not, and a line given one of them has it in the whole file", async () => {
  const style = (id: string, name: string): string => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:rPr><w:b/></w:rPr></w:style>`;
  const file = word(para(run("One.")) + para(run("Two.")), { styles: style("Berth1", "Berth name") + style("Keys", "Keys and doors") });
  const has = (small: Uint8Array): string[] => ["Berth1", "Keys"].filter((id) => partOf(small, "/word/styles.xml").includes(`w:styleId="${id}"`));
  for (const [styles, there, notes] of [[[], [], []], [["berth NAME"], ["Berth1"], []], [["Keys", "Sails"], ["Keys"], ["style_unknown"]], ["all", ["Berth1", "Keys"], []]] as const)
    for (const open of [false, true]) {
      forget();
      if (open) await linesOf(file);
      const r = await cut(file, [{ at: 1 }], { styles });
      if (!r.ok) throw new Error("no cut");
      expect(has(r.file)).toEqual(there);
      expect(r.notes.map((n) => n.code)).toEqual(notes);
    }
  const base = await cut(file, [{ at: 1 }], { styles: ["Berth name"] });
  if (!base.ok) throw new Error("no cut");
  const theirs = replaced(base.file, "/word/document.xml", (x) => x.replace(/<w:p[^>]*>(?=<w:r>)/u, (p) => `${p}<w:pPr><w:pStyle w:val="Berth1"/></w:pPr>`));
  const r = await joined({ base, theirs, now: file });
  expect(partOf(r.file)).toMatch(/<w:pStyle w:val="Berth1"\/><\/w:pPr><w:r><w:t[^>]*>Two\./u);
  expect(partOf(r.file, "/word/styles.xml")).toBe(partOf(file, "/word/styles.xml"));
  expect(await cut(file, [{ at: 1 }], { styles: "some" as "all" })).toMatchObject({ ok: false, refused: [{ code: "styles_unread" }] });
});

test("a paragraph of the markup that is no line of the file is refused as one", async () => {
  const file = replaced(word(para(run("One."))), "/word/document.xml", (x) => x.replace("</w:body>", `</w:body><w:body>${para(run("Two."))}</w:body>`));
  for (const open of [false, true]) {
    forget();
    if (open) await linesOf(file);
    expect(await cut(file, [{ at: 1 }])).toMatchObject({ ok: false, refused: [{ code: "line_unknown" }] });
  }
});

test("with `beside` the lines before and after the cut are in it as shown, so that a line taken out is told from an emptied one", async () => {
  const names = ["One.", "Two.", "Three.", "Four."];
  const file = word(names.map((t) => para(run(t))).join("") + table([["Berth", "Length"]]) + para(run("End.")));
  const swap = (small: Uint8Array, was: string, now: string): Uint8Array => replaced(small, "/word/document.xml", (x) => x.replace(was, () => now));
  for (const open of [false, true]) {
    forget();
    if (open) await linesOf(file);
    const base = await cut(file, [{ at: 1 }], { beside: true });
    if (!base.ok) throw new Error("no cut");
    expect(base.places.blocks).toMatchObject([{ at: 0, cutAt: 0, count: 1, shown: true }, { at: 1, cutAt: 1, count: 1 }, { at: 2, cutAt: 2, count: 1, shown: true }]);
    const out = await joined({ base, theirs: swap(base.file, para(run("Two.")), ""), now: file });
    expect((await texts(out.file)).slice(0, 3)).toEqual(["One.", "Three.", "Four."]);
    expect(out.cut.places.blocks.map((b) => b.shown ?? false)).toEqual([true, false, true]);
    const back = await joined({ base: out.cut, theirs: base.file, now: out.file });
    expect(await texts(back.file)).toEqual(await texts(file));
    const empty = await joined({ base, theirs: swap(base.file, run("Two."), ""), now: file });
    expect((await texts(empty.file)).slice(0, 3)).toEqual(["One.", "", "Three."]);
    // A table beside is not brought, and a first line has none before it.
    const last = await cut(file, [{ at: 3 }], { beside: true });
    const first = await cut(file, [{ at: 0 }], { beside: true });
    expect([last, first].map((c) => c.ok && c.places.blocks.map((b) => [b.at, b.shown ?? false]))).toEqual([[[2, true], [3, false]], [[0, false], [1, true]]]);
  }
});
