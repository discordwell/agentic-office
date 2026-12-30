// What a change brings into a cut or takes out of it, back in the whole file: new things under names that are free there,
// also at the next join, and what the cut showed only a part of left whole.
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage, partBytes } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { cut, join, type CutFile } from "../index.ts";
import { changed, linesOf, texts } from "../testing/calls.ts";
import { BY, cutOf, joined } from "../testing/cuts.ts";
import { commented, field, ITEM, link, marked, noteMark, para, partOf, replaced, run, table, word } from "../testing/word.ts";

const DOC = "/word/document.xml";
const RELS = "/word/_rels/document.xml.rels";
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const swap = (file: Uint8Array, was: string | RegExp, now: string, part = DOC): Uint8Array =>
  replaced(file, part, (xml) => {
    const made = xml.replace(was, () => now);
    if (made === xml) throw new Error(`${part} has no ${was}`);
    return made;
  });
/** The file with a part more, related to its body. */
const withPart = (file: Uint8Array, kind: string, name: string, id: string, type: string, text: string): Uint8Array =>
  replaced(
    swap(
      swap(file, "</Relationships>", `<Relationship Id="${id}" Type="${OFFICE}/${kind}" Target="${name}"/></Relationships>`, RELS),
      "</Types>",
      `<Override PartName="/word/${name}" ContentType="${type}"/></Types>`,
      "/[Content_Types].xml",
    ),
    `/word/${name}`,
    () => text,
  );
const WORDS = (kind: string): string => `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`;
const asKept = ({ file, places }: CutFile): CutFile => ({ file, places: JSON.parse(JSON.stringify(places)) as CutFile["places"] });
/** The words of each paragraph of the body. */
const linesIn = (file: Uint8Array): string[] => (partOf(file).match(/<w:p(?: [^>]*)?\/>|<w:p[ >].*?<\/w:p>/gsu) ?? []).map((p) => p.replace(/<[^>]*>/gu, ""));
const byLetters = (...names: readonly string[]): Uint8Array => word(names.map((t, k) => para(run(t), { id: `1111000${k + 1}` })).join(""));

const picture = (id: string): string =>
  `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="9" cy="9"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${id}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const withPicture = (file: Uint8Array, words: string, svg: string): Uint8Array =>
  swap(withPart(file, "image", "media/image1.svg", "rId4", "image/svg+xml", svg), run(words), run(words) + picture("rId4"));
/** What each picture and link of the body leads to: a part's text, or an address. */
const ledTo = (file: Uint8Array): string[] => {
  const r = openPackage(file, DEFAULT_LIMITS);
  return [...partOf(file).matchAll(/ r:(?:embed|id)="(\w+)"/gu)].map(([, id]) => {
    const target = /Target="([^"]*)"/u.exec(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`, "u").exec(partOf(file, RELS))?.[0] ?? "")?.[1] ?? "nowhere";
    const held = r.ok && target.startsWith("media/") ? partBytes(r.doc, `/word/${target}`) : undefined;
    return held?.ok === true ? new TextDecoder().decode(held.bytes) : target;
  });
};

test("a note that came under another number is the same note at the next join, and nobody else's is written over", async () => {
  const file = word(para(run("Gate.") + noteMark(1)) + para(run("Keys.") + noteMark(2)) + para(run("Beam.")), { footnotes: { 1: "At dusk.", 2: "By the door." } });
  const base = await cutOf(file, "Gate", "Beam");
  const noted = swap(base.file, "</w:footnotes>", `<w:footnote w:id="2">${para(`<w:r><w:footnoteRef/></w:r>${run(" Twice.")}`)}</w:footnote></w:footnotes>`, "/word/footnotes.xml");
  const first = await joined({ base, theirs: swap(noted, run("Beam."), run("Beam.") + noteMark(2)), now: file });
  const note = await joined({ base: asKept(first.cut), theirs: swap(first.cut.file, "Twice.", "Thrice.", "/word/footnotes.xml"), now: first.file });
  expect((await texts(note.file)).slice(3)).toEqual(["[^1]: At dusk.", "[^2]: By the door.", "[^3]: Thrice."]);
  const words = await joined({ base: asKept(first.cut), theirs: swap(first.cut.file, "Beam.", "Beams."), now: first.file });
  expect(await texts(words.file)).toEqual(["Gate.[^1]", "Keys.[^2]", "Beams.[^3]", "[^1]: At dusk.", "[^2]: By the door.", "[^3]: Twice."]);
});

test("a line that now has no more is not taken for another that reads like it, nor a blank line for one elsewhere", async () => {
  const fees = byLetters("Fees.", "The club pays the first fee within 30 days.", "The club pays the second fee within 60 days.", "End.");
  for (const lines of [["Fees", "first fee"], ["first fee"]]) {
    const base = await cutOf(fees, ...lines);
    const files = { base, theirs: swap(base.file, "30 days", "30 days of notice"), now: swap(fees, /<w:p w14:paraId="11110002">.*?<\/w:p>/u, "") };
    expect(await texts((await joined(files)).file)).toEqual(["Fees.", "The club pays the first fee within 30 days of notice.", "The club pays the second fee within 60 days.", "End."]);
  }
  // Without ids: a blank line, and one of two that read the same, by what stands beside them.
  const plain = word(["Title.", "", "Signed:", "One text.", "", "The gate is shut.", "Signed:", "End."].map((t) => para(t === "" ? "" : run(t))).join(""));
  const now = swap(plain, "<w:body>", `<w:body>${para(run("New 1."))}${para(run("New 2."))}`);
  const names = (await linesOf(plain)).map((l) => l.line);
  const blank = await cut(plain, names.slice(4, 6));
  const signed = await cut(plain, names.slice(6, 7));
  if (!blank.ok || !signed.ok) throw new Error("no cut");
  const above = await joined({ base: blank, theirs: swap(blank.file, "<w:p></w:p>", para(run("Above the gate."))), now });
  expect((await texts(above.file)).slice(2)).toEqual(["Title.", "", "Signed:", "One text.", "Above the gate.", "The gate is shut.", "Signed:", "End."]);
  const second = await joined({ base: signed, theirs: swap(signed.file, "Signed:", "Signed: Tern"), now });
  expect((await texts(second.file)).slice(2)).toEqual(["Title.", "", "Signed:", "One text.", "", "The gate is shut.", "Signed: Tern", "End."]);
});

test("a new picture has its own bytes, though the whole file has another under its name and id", async () => {
  const file = withPicture(word(para(run("First.")) + para(run("Map."))), "Map.", "<svg>the map</svg>");
  const base = await cutOf(file, "First");
  const r = await joined({ base, theirs: withPicture(base.file, "First.", "<svg>mine</svg>"), now: file });
  expect(new Set(partOf(r.file).match(/r:embed="\w+"/gu)).size).toBe(2);
  expect(partOf(r.file, RELS).match(/Target="media/gu)).toHaveLength(2);
  expect(ledTo(r.file)).toEqual(["<svg>mine</svg>", "<svg>the map</svg>"]);
});

test("the small file that a join gives back has the style that a line names which came into it", async () => {
  const title = { props: '<w:pStyle w:val="Title"/>' };
  const file = word(para(run("Boats for hire."), title) + para(run("Two oars each.")), { styles: '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style>' });
  const base = await cutOf(file, "Two oars");
  const r = await joined({ base, theirs: swap(base.file, "<w:body>", `<w:body>${para(run("Boats."), title)}`), now: file });
  expect([partOf(r.file), partOf(r.cut.file)]).toEqual([expect.stringContaining(para(run("Boats."), title)), expect.stringContaining('<w:pStyle w:val="Title"/>')]);
  expect(partOf(r.cut.file, "/word/styles.xml")).toContain('w:styleId="Title"');
});

test("a new row stands beside the one it was put in at, and a new column in every row", async () => {
  const file = word(para(run("Top.")) + table([["Berth", "Length"], ["Tern", "9 m"], ["Heron", "7 m"]]));
  const base = await cutOf(file, "Heron");
  const cell = (text: string): string => `<w:tc>${para(run(text))}</w:tc>`;
  const r = await joined({ base, theirs: swap(base.file, /<w:tr>(?=(?:(?!<w:tr>).)*Heron)/u, `<w:tr>${cell("Skua")}${cell("5 m")}</w:tr><w:tr>`), now: file });
  expect((await texts(r.file)).filter((t) => t.startsWith("|"))).toEqual(["| Berth | Length |", "| Tern | 9 m |", "| Skua | 5 m |", "| Heron | 7 m |"]);
  const wider = replaced(base.file, DOC, (xml) => xml.replace("</w:tblGrid>", '<w:gridCol w:w="900"/></w:tblGrid>').replace(/<\/w:tr>/gu, `${cell("x")}</w:tr>`));
  expect((await texts((await joined({ base, theirs: wider, now: file })).file)).filter((t) => t.startsWith("|"))[2]).toBe("| Heron | 7 m | x |");
});

test("what runs on outside the cut keeps its comment, its bookmark and both ends of its field", async () => {
  const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const said = '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>';
  const file = word(
    para(run("Top.")) +
      para(`<w:commentRangeStart w:id="1"/>${run("First.")}`) +
      para(`<w:bookmarkStart w:id="5" w:name="Kept"/>${run("Middle.")}`) +
      para(`${run("Last.")}<w:bookmarkEnd w:id="5"/>${said}`) +
      para(`${mark("begin")}<w:r><w:instrText> TOC </w:instrText></w:r>${mark("separate")}${run("One 1")}`) +
      para(run("Two 2") + mark("end")) +
      para(run("End.")),
    { comments: { 1: "On all three." } },
  );
  const base = await cutOf(file, "Top", "Middle", "One 1");
  const theirs = replaced(base.file, DOC, (xml) => xml.replace(/(?<=Top\.<\/w:t><\/w:r><\/w:p>).*(?=<w:sectPr)/su, ""));
  const xml = partOf((await joined({ base, theirs, now: file })).file);
  expect(xml).not.toContain("Middle.");
  expect(xml).not.toContain("One 1");
  expect(xml.match(/fldCharType="\w+"/gu)).toEqual(['fldCharType="begin"', 'fldCharType="separate"', 'fldCharType="end"']);
  expect(xml.match(/<w:(?:bookmark|comment)\w+/gu)).toEqual(["<w:commentRangeStart", "<w:bookmarkStart", "<w:bookmarkEnd", "<w:commentRangeEnd", "<w:commentReference"]);
  expect(partOf((await joined({ base, theirs, now: file })).file, "/word/comments.xml")).toContain("On all three.");
});

test("places that are not the cut's are refused, and nothing is written elsewhere", async () => {
  const file = word(["One.", "Two.", "Three."].map((t) => para(run(t))).join(""));
  const base = await cutOf(file, "Two");
  const theirs = (await changed(base.file, [{ find: "Two", text: "Two, typed" }])).file;
  const [block] = base.places.blocks;
  if (block === undefined) throw new Error("no block");
  for (const blocks of [[], [{ ...block, at: 99 }], [{ ...block, at: 2 }], [{ ...block, partName: "/word/header9.xml" }]])
    expect(await join({ base: { file: base.file, places: { ...base.places, blocks } }, theirs, now: file }, BY)).toMatchObject({ ok: false, refused: [{ code: "places_unread" }] });
});

test("a link and a picture that a removal took out of the whole file lead where they did when their line comes back", async () => {
  const lines = para(run("The rules are ") + link("rId9", run("here")) + run(".")) + para(run("Map."));
  const file = withPicture(word(para(run("First.")) + lines + para(run("End.")), { links: { rId9: "https://club.example/rules" } }), "Map.", "<svg>the map</svg>");
  const base = await cutOf(file, "The rules", "Map.");
  const gone = await joined({ base, theirs: (await changed(base.file, (await linesOf(base.file)).map((l) => ({ remove: l.line })))).file, now: file });
  expect(ledTo(gone.file)).toEqual([]);
  const back = await joined({ base: asKept(gone.cut), theirs: base.file, now: gone.file });
  expect(ledTo(back.file)).toEqual(["https://club.example/rules", "<svg>the map</svg>"]);
  expect(await texts(back.file)).toEqual(await texts(file));
});

const HEAD = (id: string, type = "default"): string => `<w:headerReference w:type="${type}" r:id="${id}"/>`;
const PAPER = '<w:pgSz w:w="12240" w:h="15840"/>';
/** The file with a header of these words under each id. */
const headed = (file: Uint8Array, heads: Readonly<Record<string, string>>): Uint8Array =>
  Object.entries(heads).reduce((made, [id, words]) => withPart(made, "header", `header-${id}.xml`, id, WORDS("header"), `<w:hdr ${W}>${para(run(words))}</w:hdr>`), file);
const sectionEnds = (file: Uint8Array): number => (partOf(file).match(/<w:sectPr/gu) ?? []).length - 1;
/** The small file without the paragraph, or the paragraph without the break, that ends a section. */
const PARAGRAPH = /<w:p(?: [^>]*)?><w:pPr>(?:<w:keepNext\/>)?<w:sectPr>(?:(?!<\/w:p>).)*<\/w:p>/u;
const BREAK = /<w:sectPr>(?:(?!<\/w:sectPr>).)*<\/w:sectPr>(?=<\/w:pPr>)/u;

test("a header that no page shows any more is told when the end of its section goes, and when the end comes back without it", async () => {
  const ends = para(run("Two."), { props: `<w:sectPr>${HEAD("rId8") + PAPER}</w:sectPr>` });
  const file = swap(headed(word(para(run("One.")) + ends + para(run("Three."))), { rId8: "The harbour office", rId9: "The boats" }), /<w:sectPr>(?!.*<w:sectPr>)/u, `<w:sectPr>${HEAD("rId9")}`);
  const base = await cutOf(file, "One.", "Two.", "Three.");
  const gone = await joined({ base, theirs: swap(base.file, BREAK, ""), now: file });
  expect(gone.notes.map((n) => [n.code, n.said.includes('"The harbour office"')])).toEqual([["header_unshown", true]]);
  expect(partOf(gone.file)).toContain(HEAD("rId9"));
  const back = await joined({ base: asKept(gone.cut), theirs: base.file, now: gone.file });
  expect(back.notes.map((n) => n.code)).toEqual(["header_missing"]);
  expect(partOf(back.file)).toBe(partOf(file).replace(HEAD("rId8"), ""));
});

test("a clause that comes in through a cut gives the clauses after it other numbers, and so does every sentence that names one", async () => {
  // Names of bookmarks can have signs that mean something in a pattern.
  const clauses = para(run("Rent."), { props: ITEM }) + para(run("Pets."), { props: ITEM }) + para(marked("_h=a.1(b", 5, run("Deposit.")), { props: ITEM });
  const file = word(clauses + para(run("See clause ") + field(" REF _h=a.1(b \\r \\h ", "3") + run(".")));
  for (const lines of [["Rent."], ["Rent.", "See clause"]]) {
    const base = await cutOf(file, ...lines);
    const rent = (await linesOf(base.file)).find((l) => l.text.includes("Rent.")) ?? { line: "" };
    const r = await joined({ base, theirs: (await changed(base.file, [{ after: rent.line, text: "- Smoke." }])).file, now: file });
    expect((await texts(r.file)).at(-1)).toContain('"4"');
    // The sentence is in the cut as the whole file has it; where it stands beside the cut, a note tells of it.
    if (lines.length === 2) expect((await texts(r.cut.file)).at(-1)).toContain('"4"');
    expect(r.notes.map((n) => n.code)).toEqual(lines.length === 2 ? [] : ["numbers_renewed"]);
    const back = await joined({ base: asKept(r.cut), theirs: base.file, now: r.file });
    expect(await texts(back.file)).toEqual(await texts(file));
  }
});

test("a line of which every word was deleted stays as an empty line, and what is typed next is in it", async () => {
  for (const ids of [true, false]) {
    const file = word(["One.", "Two.", "Three.", "Four."].map((t, k) => para(run(t), ids ? { id: `1111000${k + 1}` } : {})).join(""));
    for (const lines of [["Two."], ["Two.", "Three."]]) {
      const base = await cutOf(file, ...lines);
      let [cutNow, now]: [CutFile, Uint8Array] = [base, file];
      const states = [base.file];
      for (const t of lines) {
        const theirs = swap(cutNow.file, run(t), "");
        const r = await joined({ base: cutNow, theirs, now });
        [cutNow, now] = [asKept(r.cut), r.file];
        states.push(r.cut.file);
      }
      expect(await texts(now)).toEqual(["One.", "Two.", "Three.", "Four."].map((t) => (lines.includes(t) ? "" : t)));
      // Its words come back at each step taken back, or others are typed.
      const other = await joined({ base: cutNow, theirs: swap(cutNow.file, /(?<=<w:p[^>]*)(?:\/>|><\/w:p>)/u, `>${run("Typed.")}</w:p>`), now });
      expect((await texts(other.file))[1]).toBe("Typed.");
      for (const theirs of states.slice(0, -1).reverse()) {
        const r = await joined({ base: cutNow, theirs, now });
        [cutNow, now] = [asKept(r.cut), r.file];
      }
      expect(await texts(now)).toEqual(["One.", "Two.", "Three.", "Four."]);
    }
  }
});

test("a line that somebody changed is told by its place from another that reads as it did", async () => {
  const pay = "Paid on the first day for the berth.";
  const page = ["Terms.", "Signed:", pay, "Date:", ""];
  // Pages that read alike, one below the other, as the cut's lines and those beside them do.
  const file = word([...page, ...page, ...page, ...page].map((t) => para(t === "" ? "" : run(t))).join(""));
  for (const at of [2, 7, 12, 17]) {
    const base = await cut(file, [{ at }]);
    if (!base.ok) throw new Error("no cut");
    let nth = 0;
    const now = replaced(file, DOC, (x) => x.replace(/first day/gu, (w) => (nth++ === (at - 2) / 5 ? "first day of the month" : w)));
    const r = await joined({ base, theirs: swap(base.file, "for the berth", "for the berth by the owner"), now }, { prefer: "theirs" });
    expect((await texts(r.file)).flatMap((t, k) => (t.includes("owner") ? [k] : []))).toEqual([at]);
    expect(r.notes).toEqual([]);
  }
});

test("lines of which nothing is left as it was stay each in its own place, and a bookmark that begins or ends in one keeps both its halves", async () => {
  const [start, end] = ['<w:bookmarkStart w:id="7" w:name="M"/>', '<w:bookmarkEnd w:id="7"/>'];
  const page = '<w:r><w:br w:type="page"/></w:r>';
  for (const [from, to] of [[0, 2], [1, 2], [1, 4], [3, 5]] as const)
    for (const second of [page, "", run("Roses grow by the wall.")]) {
      const lines = [run("The beds."), "", run("Tulips by the gate."), run("The fence is low."), second, run("See you on Sunday.")];
      const file = word(lines.map((x, k) => para(`${k === from ? start : ""}${x}${k === to ? end : ""}`)).join(""));
      const base = await cut(file, [{ at: 1 }, { at: 4 }]);
      if (!base.ok) throw new Error("no cut");
      const typed = ["Dear Rose,", "Please bring gloves."];
      let nth = -1;
      const theirs = replaced(base.file, DOC, (x) =>
        x.replace(/<w:p>(.*?)<\/w:p>|<w:p\/>/gsu, (_, inside: string | undefined) => {
          nth++;
          const k = base.places.blocks.findIndex((b) => b.cutAt === nth);
          const marks = (inside ?? "").match(/<w:bookmark[^>]*>/gu)?.join("") ?? "";
          return k < 0 ? _ : para(marks.includes("Start") ? marks + run(typed[k] ?? "") : run(typed[k] ?? "") + marks);
        }),
      );
      const r = await joined({ base, theirs, now: file });
      const all = (partOf(r.file).match(/<w:p>.*?<\/w:p>/gsu) ?? []).map((p) => p.replace(/<[^>]*>/gu, ""));
      expect(all).toEqual(["The beds.", "Dear Rose,", "Tulips by the gate.", "The fence is low.", "Please bring gloves.", "See you on Sunday."]);
      expect(partOf(r.file).match(/<w:bookmark(?:Start|End)/gu)).toEqual(["<w:bookmarkStart", "<w:bookmarkEnd"]);
    }
});

/** The lines of a file by their marks: `ids`, or none as from another program. */
const lined = (ids: boolean, lines: readonly string[]): readonly string[] => lines.map((x, k) => para(x, ids ? { id: `1111000${k + 1}` } : {}));

test("Enter in a line of a cut parts it in the whole file at its own place, wherever it stands in the cut, whichever part keeps its name and whatever else goes in the same save", async () => {
  const TAB = "<w:r><w:tab/></w:r>";
  const file = ["Dear Rose,", "Two boats left.", "Tulips grow by the gate.", "Three men stayed."];
  const parted = (at: number, ...parts: string[]): string[] => file.flatMap((t, k) => (k === at ? parts : [t]));
  for (const ids of [true, false]) {
    const all = lined(ids, file.map((t) => run(t)));
    const [, two = "", tulips = ""] = all;
    /** The line's paragraph with other words, under its name. */
    const named = (p: string, words: string): string => p.replace(/<w:r>.*<\/w:r>/su, words === "" ? "" : run(words));
    const other = (...words: string[]): string => words.map((t) => para(run(t))).join("");
    type Case = readonly [cut: readonly number[], was: string, now: string, reads: readonly string[]];
    const cases: Case[] = [
      ...[[2], [1, 2], [0, 2], [2, 3]].flatMap((cut): Case[] => [
        [cut, tulips, named(tulips, "Tulips grow") + other(" by the gate."), parted(2, "Tulips grow", " by the gate.")],
        [cut, tulips, other("Tulips grow") + named(tulips, " by the gate."), parted(2, "Tulips grow", " by the gate.")],
        [cut, tulips, named(tulips, "Roses") + other(" grow by", " the gate."), parted(2, "Roses", " grow by", " the gate.")],
      ]),
      // Enter in the one, and the other taken out, changed or parted too.
      [[1, 2], two + tulips, named(two, "Two boats") + other(" left."), ["Dear Rose,", "Two boats", " left.", "Three men stayed."]],
      [[1, 2], two + tulips, named(two, "Two ships left.Tulips grow by the gate."), ["Dear Rose,", "Two ships left.Tulips grow by the gate.", "Three men stayed."]],
      [[1, 2], two + tulips, named(two, "Two boats") + other(" left.") + named(tulips, "Tulips grow") + other(" by the gate."), ["Dear Rose,", "Two boats", " left.", "Tulips grow", " by the gate.", "Three men stayed."]],
      ...(ids ? [[[0, 2], tulips, named(tulips, "") + other("Tulips", " grow by the gate."), parted(2, "", "Tulips", " grow by the gate.")] as Case] : []),
    ];
    for (const [lines, was, now, reads] of cases) {
      const base = await cut(word(all.join("")), lines.map((at) => ({ at })));
      if (!base.ok) throw new Error("no cut");
      const r = await joined({ base, theirs: swap(base.file, was, now), now: swap(word(all.join("")), "Dear Rose,", "Dear Rose and Fern,") });
      expect([linesIn(r.file), r.clashes]).toEqual([reads.map((t) => t.replace("Rose,", "Rose and Fern,")), []]);
    }
  }
  // Behind a tab, the name with the second part.
  const [before, tabbed] = [para(run("One.")), para(run("Four") + TAB + run("ropes held."), { id: "11110003" })];
  const base = await cut(word(before + tabbed), [{ at: 1 }]);
  if (!base.ok) throw new Error("no cut");
  expect(linesIn((await joined({ base, theirs: swap(base.file, tabbed, para(run("Four") + TAB) + para(run("ropes held."), { id: "11110003" })), now: word(before + tabbed) })).file)).toEqual(["One.", "Four", "ropes held."]);
});

test("Enter in a line with a bookmark round it keeps the bookmark on both parts, and the places say where each part is for the next join", async () => {
  const [START, END] = ['<w:bookmarkStart w:id="7" w:name="_Ref1"/>', '<w:bookmarkEnd w:id="7"/>'];
  const tulips = para(marked("_Ref1", 7, run("Tulips grow by the gate.")));
  const file = word(para(run("The beds.")) + tulips + para(run("Please bring gloves.")));
  const base = await cutOf(file, "The beds", "Tulips", "gloves");
  const r = await joined({ base, theirs: swap(base.file, tulips, para(START + run("Tulips grow")) + para(run("By the gate.") + END)), now: file });
  expect(partOf(r.file)).toContain(para(START + run("Tulips grow")));
  expect(r.cut.places.blocks.map((b) => b.at)).toEqual([0, 1, 2, 3]);
  const next = await joined({ base: asKept(r.cut), theirs: swap(r.cut.file, "By the gate.", "By the pond."), now: r.file });
  expect(await texts(next.file)).toEqual(["The beds.", "Tulips grow", "By the pond.", "Please bring gloves."]);
});

test("the end of a section on a line that the cut has not goes from that line, which stays, and comes back to it", async () => {
  const props = `<w:keepNext/><w:sectPr>${HEAD("rId8") + PAPER}</w:sectPr>`;
  const file = headed(word(para(run("One.")) + para(run("Two."), { props }) + para(run("Three.")) + para(run("Four."))), { rId8: "Head." });
  const base = await cutOf(file, "One.", "Four.");
  const now = swap(file, "Two.", "Two boats.");
  const gone = await joined({ base, theirs: swap(base.file, PARAGRAPH, ""), now });
  expect([sectionEnds(gone.file), linesIn(gone.file)]).toEqual([0, ["One.", "Two boats.", "Three.", "Four."]]);
  expect(partOf(gone.file)).toContain(HEAD("rId8"));
  const back = await joined({ base: asKept(gone.cut), theirs: base.file, now: gone.file });
  expect(partOf(back.file)).toBe(partOf(now));
  expect(partOf((await joined({ base: asKept(back.cut), theirs: gone.cut.file, now: back.file })).file)).toBe(partOf(gone.file));
});

test("a line that a cut writes its own way goes from the whole file as it goes from one that nobody cut", async () => {
  const [top, end] = [para(run("Top.")), para(run("End."))];
  const line = (words: string, runs = run(words), props = ""): string => para(runs, { props });
  const three = (props: string): string => top + ["Alder.", "Birch.", "Cedar."].map((t) => line(t, run(t), props)).join("") + end;
  const notes = { footnotes: { 1: "At dusk.", 2: "By the door.", 3: "Of oak." } };
  const noted = top + ["Alder.", "Birch.", "Cedar."].map((t, k) => line(t, run(t) + noteMark(k + 1))).join("") + end;
  const kinds: readonly (readonly [name: string, file: Uint8Array, cut: readonly string[], goes: string])[] = [
    ["an item in a list of the cut's own", word(three(ITEM)), ["Alder.", "Cedar."], "Cedar."],
    ["a note that starts at another number", word(noted, notes), ["Birch.", "Cedar."], "Birch."],
    ["the last note", word(noted, notes), ["Birch.", "Cedar."], "Cedar."],
    ["the start of a bookmark that ends past the cut", word(top + line("Alder.", `<w:bookmarkStart w:id="5" w:name="both"/>${run("Alder.")}`) + line("Birch.", `${run("Birch.")}<w:bookmarkEnd w:id="5"/>`) + end), ["Top.", "Alder."], "Alder."],
    ["a line under a comment", word(top + line("Alder.", commented(1, run("Alder."))) + line("Birch.") + end, { comments: { 1: "Why?" } }), ["Alder.", "Birch."], "Alder."],
    ["a line beside a table", word(top + table([["A", "1"]]) + line("Birch.") + end), ["1", "Birch."], "Birch."],
  ];
  const without = (file: Uint8Array, words: string): Uint8Array => swap(file, new RegExp(`<w:p(?: [^>]*)?>(?:(?!</w:p>).)*${words.replace(".", "\\.")}(?:(?!</w:p>).)*</w:p>`, "u"), "");
  for (const [name, file, words, goes] of kinds) {
    const base = await cutOf(file, ...words);
    const parted = await joined({ base, theirs: without(base.file, goes), now: file });
    const whole = await join({ base: file, theirs: without(file, goes), now: file }, BY);
    expect(await texts(parted.file), name).toEqual(whole.ok ? await texts(whole.file) : whole);
    expect(linesIn(parted.file), name).not.toContain(goes);
    const back = await joined({ base: asKept(parted.cut), theirs: base.file, now: parted.file });
    expect(await texts(back.file), name).toEqual(await texts(file));
  }
});
