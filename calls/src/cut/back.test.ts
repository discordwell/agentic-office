// What a change brings into a cut or takes out of it, back in the whole file: new things under names that are free there,
// also at the next join, and what the cut showed only a part of left whole.
import type { OpenDocument } from "@agentic-office/contracts";
import { askedAt, cutDocument, DEFAULT_LIMITS, openPackage, partBytes, pasteCut } from "@agentic-office/service/core";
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

test("a paragraph typed under the id of another one of the whole file is found again by the id it has there", async () => {
  const file = byLetters("One.", "Two.", "Three.", "Four.");
  const base = await cutOf(file, "Two.");
  const first = await joined({ base, theirs: swap(base.file, /(?<=Two\.<\/w:t><\/w:r><\/w:p>)/u, para(run("Typed."), { id: "11110004" })), now: file });
  const now = swap(first.file, "One.", "One!");
  const second = await joined({ base: asKept(first.cut), theirs: swap(first.cut.file, "Typed.", "Typed on."), now });
  expect(await texts(second.file)).toEqual(["One!", "Two.", "Typed on.", "Three.", "Four."]);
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

test("a link that leads elsewhere in the cut does so in the whole file, and another of the same address does not", () => {
  const opened = (bytes: Uint8Array): OpenDocument => {
    const r = openPackage(bytes, DEFAULT_LIMITS);
    if (!r.ok) throw new Error(r.refusal.detail);
    return r.doc;
  };
  const long = opened(word(para(run("See ") + link("rIdA", run("the map"))) + para(run("Again ") + link("rIdA", run("the map"))), { links: { rIdA: "https://example.org/map" } }));
  const made = cutDocument(long, askedAt(long, { at: 0 }) ?? []);
  if (!made.ok) throw new Error(made.refusal.detail);
  const { bytes, places, lists, sections, beside } = made;
  const now = swap(bytes, "example.org/map", "example.org/new", RELS);
  const r = pasteCut(long, opened(bytes), { blocks: places, lists, sections, renamed: [], beside }, opened(now));
  if (!r.ok) throw new Error("not put back");
  const leads = [...partOf(r.bytes).matchAll(/r:id="(\w+)"/gu)].map(([, id]) => new RegExp(`Id="${id}"[^>]*Target="([^"]*)"`, "u").exec(partOf(r.bytes, RELS))?.[1]);
  expect(leads).toEqual(["https://example.org/new", "https://example.org/map"]);
});

test("each section keeps its header where a cut has the ends of two that look the same", async () => {
  const ends = (k: number): string => `<w:sectPr><w:headerReference w:type="default" r:id="h${k}"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`;
  let file = word(para(run("End of one."), { props: ends(1) }) + para(run("End of two."), { props: ends(2) }) + para(run("Last.")));
  for (const k of [1, 2]) file = withPart(file, "header", `h${k}.xml`, `h${k}`, WORDS("header"), `<w:hdr ${W}>${para(run(`Header ${k}`))}</w:hdr>`);
  const base = await cutOf(file, "End of one", "End of two");
  const r = await joined({ base, theirs: swap(base.file, "End of one", "End of 1"), now: file });
  expect((await texts(r.file)).filter((t) => t.includes("Header"))).toEqual((await texts(file)).filter((t) => t.includes("Header")));
});

test("after a section break came in, a change of the paper still arrives", async () => {
  const file = word([1, 2, 3].map((k) => para(run(`Line ${k}.`))).join(""));
  const base = await cutOf(file, "Line 2", "Line 3");
  const page = /<w:sectPr>.*<\/w:sectPr>/u.exec(partOf(base.file))?.[0] ?? "";
  const first = await joined({ base, theirs: swap(base.file, run("Line 2."), `<w:pPr>${page}</w:pPr>${run("Line 2.")}`), now: file });
  expect(first.cut.places.sections).toEqual([0, 1]);
  const wide = swap(first.cut.file, /<w:pgSz[^>]*>(?!.*<w:pgSz)/u, '<w:pgSz w:w="16838" w:h="11906"/>');
  const second = await joined({ base: asKept(first.cut), theirs: wide, now: first.file });
  expect(partOf(second.file).match(/w:w="\d+" w:h="\d+"/gu)).toEqual(['w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906"']);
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

test("settings that the cut left out stay, and a new style brings its list", async () => {
  const file = word(para(run("Alpha.")) + para(run("Beta.")), { header: para(run("Head")), settings: "<w:evenAndOddHeaders/>" });
  const base = await cutOf(file, "Beta");
  const noted = withPart(base.file, "footnotes", "footnotes.xml", "rIdN", WORDS("footnotes"), `<w:footnotes ${W}><w:footnote w:id="1">${para(`<w:r><w:footnoteRef/></w:r>${run(" A note.")}`)}</w:footnote></w:footnotes>`);
  const r = await joined({ base, theirs: swap(noted, run("Beta."), run("Beta.") + noteMark(1)), now: file });
  expect(partOf(r.file, "/word/settings.xml")).toContain("evenAndOddHeaders");
  expect(await texts(r.file)).toContain("[^1]: A note.");

  const list = '<w:abstractNum w:abstractNumId="77"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum><w:num w:numId="77"><w:abstractNumId w:val="77"/></w:num>';
  const style = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Clause"><w:name w:val="Clause"/><w:pPr><w:numPr><w:numId w:val="77"/></w:numPr></w:pPr></w:style></w:styles>';
  const numbered = replaced(swap(base.file, "</w:styles>", style, "/word/styles.xml"), "/word/numbering.xml", (xml) => xml.replace(/<\/w:numbering>|\/>\s*$/u, (end) => (end.startsWith("/>") ? `>${list}</w:numbering>` : list + end)));
  const theirs = swap(numbered, para(run("Beta.")), para(run("Beta."), { props: '<w:pStyle w:val="Clause"/>' }));
  expect((await texts((await joined({ base, theirs, now: file })).file))[1]).toContain("⟨I)⟩ Beta.");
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

test("the last line of a section goes from its paragraph, whose break and header stay, and comes back into it", async () => {
  const sect = '<w:sectPr><w:headerReference w:type="first" r:id="rId8"/><w:pgSz w:w="12240" w:h="15840"/><w:titlePg/></w:sectPr>';
  const file = withPart(word(para(run("One.")) + para(run("Two."), { props: sect }) + para(run("Three."))), "header", "header8.xml", "rId8", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", `<w:hdr ${W}>${para(run("Head."))}</w:hdr>`);
  const base = await cutOf(file, "Two.");
  const two = (await linesOf(base.file)).find((l) => l.text.includes("Two.")) ?? { line: "" };
  const gone = await joined({ base, theirs: (await changed(base.file, [{ remove: two.line }])).file, now: file });
  expect(partOf(gone.file)).toContain(sect);
  expect(partOf(gone.file)).not.toContain("Two.");
  const back = await joined({ base: asKept(gone.cut), theirs: base.file, now: gone.file });
  expect(partOf(back.file).match(/<w:sectPr/gu)).toEqual(partOf(file).match(/<w:sectPr/gu));
  expect(partOf(back.file)).toContain(sect);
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

test("the end of a section that somebody takes out of a cut goes from the whole file, whatever of the section the cut had not shown, and comes back as it was", async () => {
  for (const [out, id] of [[PARAGRAPH, "11110003"], [PARAGRAPH, undefined], [BREAK, "11110003"]] as const)
    for (const props of [PAPER, HEAD("rId8") + PAPER, `${PAPER}<w:titlePg/>`, `${HEAD("rId8") + HEAD("rId9", "first") + PAPER}<w:titlePg/>`]) {
      const ends = para("", { props: `<w:sectPr>${props}</w:sectPr>`, ...(id === undefined ? {} : { id }) });
      const file = headed(word(para(run("One.")) + para(run("Two.")) + ends + para(run("Three.")) + para(run("Four."))), { rId8: "Head.", rId9: "First." });
      const lines = await linesOf(file);
      const at = lines.findIndex((l) => l.text === "Two.");
      const base = await cut(file, lines.slice(at, at + 3).map((l) => l.line));
      if (!base.ok) throw new Error(JSON.stringify(base.refused));
      const gone = await joined({ base, theirs: swap(base.file, out, ""), now: file });
      expect([sectionEnds(gone.file), gone.changes[0]?.kind, gone.notes]).toEqual([0, "removed", []]);
      // The section after it showed the header by going on from it, and shows it still.
      expect(partOf(gone.file).includes(HEAD("rId8"))).toBe(props.includes(HEAD("rId8")));
      const back = await joined({ base: asKept(gone.cut), theirs: base.file, now: gone.file });
      expect(partOf(back.file)).toBe(partOf(file));
      expect(back.cut.places.ends).toBeUndefined();
    }
});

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

test("the same join sent a second time, as after a lost connection, changes nothing more", async () => {
  for (const ids of [true, false]) {
    const file = word(["One.", "Two is here.", "Three.", "Four."].map((t, k) => para(run(t), ids ? { id: `1111000${k + 1}` } : {})).join(""));
    for (const lines of [["Two is"], ["One.", "Four."]]) {
      const base = await cutOf(file, ...lines);
      const [first] = await linesOf(base.file);
      for (const edit of [{ after: first?.line ?? "", text: "A new line." }, { line: first?.line ?? "", text: "Nothing of it was kept at all." }]) {
        const theirs = (await changed(base.file, [edit])).file;
        const once = await joined({ base, theirs, now: file });
        const twice = await joined({ base, theirs, now: once.file });
        expect(await texts(twice.file)).toEqual(await texts(once.file));
        expect(twice.clashes).toEqual([]);
      }
    }
  }
});

test("lines taken out at several places come back each where it stood and in its own list, also where somebody else changed the file meanwhile", async () => {
  const names = ["One.", "Two.", "Three.", "Four.", "Five."];
  for (const ids of [true, false]) {
    const file = word(names.map((t, k) => para(run(t), { ...(ids ? { id: `1111000${k + 1}` } : {}), ...(k % 2 === 1 ? { props: ITEM } : {}) })).join(""));
    for (const [stays, ...lines] of [["One.", "Two."], ["Five.", "Two.", "Three."], ["Three.", "One.", "Two.", "Four."], ["Four.", "Two.", "Three.", "Five."]] as const) {
      const base = await cutOf(file, stays, ...lines);
      const out = await joined({ base, theirs: (await changed(base.file, (await linesOf(base.file)).flatMap((l) => (l.text.includes(stays) ? [] : [{ remove: l.line }])))).file, now: file });
      const left = names.filter((t) => !(lines as readonly string[]).includes(t));
      expect((await texts(out.file)).map((t) => t.replace(/^.* /u, ""))).toEqual(left);
      const moved = swap(out.file, "<w:body>", `<w:body>${para(run("New."))}`);
      for (const [now, more] of [[out.file, []], [moved, ["New."]]] as const) {
        const back = await joined({ base: asKept(out.cut), theirs: base.file, now });
        expect(await texts(back.file)).toEqual([...more, ...(await texts(file))]);
      }
    }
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

test("what was taken out of a cut comes back where it stood, though its neighbours there are not the cut's", async () => {
  const file = word(
    ["One.", "Two.", "Three.", "Four.", "Five.", "Six."].map((t) => para(run(t))).join("") + table([["Berth", "Length"], ["Tern", "9 m"], ["Heron", "7 m"]]) + para(run("End.")),
  );
  const base = await cutOf(file, "Two.", "Five.", "Tern |", "End.");
  const taken = async (...words: readonly string[]): Promise<Uint8Array> =>
    (await changed(base.file, (await linesOf(base.file)).flatMap((l) => (words.some((w) => l.text.includes(w)) ? [{ remove: l.line }] : [])))).file;
  for (const words of [["Two."], ["Five."], ["Two.", "Five."], ["Tern"], ["Five.", "Tern"]]) {
    const out = await joined({ base, theirs: await taken(...words), now: file });
    expect((await texts(out.file)).filter((t) => words.some((w) => t.includes(w)))).toEqual([]);
    // The table is there still, and nobody says that it went.
    expect(out.changes.map((c) => c.kind)).toEqual(words.map(() => "removed"));
    const back = await joined({ base: asKept(out.cut), theirs: base.file, now: out.file });
    expect(await texts(back.file)).toEqual(await texts(file));
    expect(back.changes.map((c) => c.kind)).toEqual(words.map(() => "added"));
  }
});

test("Enter in a line of the cut parts it in the whole file too, wherever the line stands in the cut and whichever half keeps its id", async () => {
  const rules = ["Transfers", "The club shall keep a list.", "The club shall tell the owner.", "End"];
  for (const ids of [true, false]) {
    const file = word(rules.map((t, k) => para(run(t), ids ? { id: `1111000${k + 1}` } : {})).join(""));
    const now = swap(file, "Transfers", "Transfers of berths");
    for (const lines of [["keep a list"], ["keep a list", "tell the owner"], ["tell the owner"]]) {
      const base = await cutOf(file, ...lines);
      const last = lines.at(-1) ?? "";
      const said = rules.find((t) => t.includes(last)) ?? "";
      const [open = ""] = new RegExp(`<w:p[^>]*>(?=<w:r><w:t[^>]*>${said})`, "u").exec(partOf(base.file)) ?? [];
      const [first, second] = [said.slice(0, 8), said.slice(8)];
      for (const halves of [`${open}${run(first)}</w:p>${para(run(second))}`, `${para(run(first))}${open}${run(second)}</w:p>`]) {
        const r = await joined({ base, theirs: swap(base.file, `${open}${run(said)}</w:p>`, halves), now });
        const want = rules.flatMap((t) => (t === said ? [first, second] : [t.replace("Transfers", "Transfers of berths")]));
        expect((await texts(r.file)).map((t) => t.trim())).toEqual(want.map((t) => t.trim()));
        expect(r.clashes).toEqual([]);
      }
    }
  }
});

test("Enter in two lines at once, one with a bookmark round it, parts both, and each half is where the places say", async () => {
  const rules = ["The beds.", "Tulips grow by the gate.", "Roses grow by the wall.", "Please bring gloves."];
  const file = word(rules.map((t, k) => para(k === 1 ? marked("_Ref1", 7, run(t)) : run(t))).join(""));
  const base = await cutOf(file, "The beds", "Tulips", "Roses", "gloves");
  const [START, END] = ['<w:bookmarkStart w:id="7" w:name="_Ref1"/>', '<w:bookmarkEnd w:id="7"/>'];
  const theirs = swap(
    swap(base.file, para(marked("_Ref1", 7, run("Tulips grow by the gate."))), para(START + run("Tulips grow")) + para(run("By the gate.") + END)),
    para(run("Roses grow by the wall.")),
    para(run("Roses grow")) + para(run("By the wall.")),
  );
  const r = await joined({ base, theirs, now: file });
  const want = ["The beds.", "Tulips grow", "By the gate.", "Roses grow", "By the wall.", "Please bring gloves."];
  expect(await texts(r.file)).toEqual(want);
  expect(r.cut.places.blocks.map((b) => b.at)).toEqual([0, 1, 2, 3, 4, 5]);
  const next = await joined({ base: asKept(r.cut), theirs: swap(r.cut.file, "By the wall.", "By the pond."), now: r.file });
  expect(await texts(next.file)).toEqual(want.map((t) => t.replace("wall", "pond")));
});

test("the parts of a line stand together in its own place, though other lines are between it and the one above in the cut", async () => {
  const lines = ["Dear Rose,", "The beds are full.", "Tulips grow by the gate.", "See you on Sunday."];
  for (const ids of [true, false]) {
    const at = (k: number): { id?: string } => (ids ? { id: `1111000${k}` } : {});
    const file = word(lines.map((t, k) => para(run(t), at(k))).join(""));
    for (const [first, ...parts] of [["Tulips", " grow by the gate."], ["Tulips grow by", " the gate."], ["Roses", " grow by the gate."], ["Tulips", " grow by", " the gate."], ...(ids ? [["", "Tulips grow by the gate."], ["", "Tulips", " grow by the gate."]] : [])] as const) {
      const base = await cut(file, [{ at: 0 }, { at: 2 }]);
      if (!base.ok) throw new Error("no cut");
      const theirs = swap(base.file, para(run("Tulips grow by the gate."), at(2)), para(first === "" ? "" : run(first ?? ""), at(2)) + parts.map((t) => para(run(t))).join(""));
      const r = await joined({ base, theirs, now: file });
      expect(linesIn(r.file)).toEqual(["Dear Rose,", "The beds are full.", first, ...parts, "See you on Sunday."]);
    }
  }
});

test("two lines made one keep a bookmark that ends in the second, whole and once", async () => {
  const [start, end] = ['<w:bookmarkStart w:id="7" w:name="M"/>', '<w:bookmarkEnd w:id="7"/>'];
  const file = word(para(run("The beds.")) + para(start + run("Tulips by the gate.")) + para(run("Roses by the wall.") + end) + para(run("See you.")));
  const base = await cutOf(file, "Tulips", "Roses");
  const theirs = swap(base.file, /(gate\.<\/w:t><\/w:r>)<\/w:p><w:p>/u, "gate.</w:t></w:r>");
  const r = await joined({ base, theirs, now: file });
  expect(linesIn(r.file)).toEqual(["The beds.", "Tulips by the gate.Roses by the wall.", "See you."]);
  expect(partOf(r.file)).toMatch(/<w:p><w:bookmarkStart [^>]*w:name="M"\/>.*Roses by the wall\.<\/w:t><\/w:r><w:bookmarkEnd [^>]*\/><\/w:p>/u);
  expect(partOf(r.file).match(/<w:bookmark/gu)).toHaveLength(2);
});

test("a bookmark that begins in a line of the cut and ends outside it stays whole, whatever is written in that line's place", async () => {
  const start = '<w:bookmarkStart w:id="7" w:name="M"/>';
  const file = word(para(run("The beds."), { id: "11110001" }) + para(start + run("Tulips by the gate."), { id: "11110002" }) + para(`${run("Roses by the wall.")}<w:bookmarkEnd w:id="7"/>`, { id: "11110003" }));
  const base = await cutOf(file, "beds", "Tulips");
  // An editor leaves the start of a bookmark at the end of the line before the one that is taken out.
  const theirs = swap(swap(base.file, para(start + run("Tulips by the gate."), { id: "11110002" }), para(run("Please bring gloves."))), para(run("The beds."), { id: "11110001" }), para(run("The beds.") + start, { id: "11110001" }));
  const first = await joined({ base, theirs, now: file });
  const next = await joined({ base: asKept(first.cut), theirs: swap(first.cut.file, "gloves", "a spade"), now: first.file });
  expect(linesIn(next.file)).toEqual(["The beds.", "Please bring a spade.", "Roses by the wall."]);
  expect(partOf(next.file).match(/<w:bookmark(?:Start|End)/gu)).toEqual(["<w:bookmarkStart", "<w:bookmarkEnd"]);
});

test("a line parted, joined or changed stands in its own place, whatever else goes in the same save", async () => {
  const lines = ["One dark night.", "Two boats left.", "Three men stayed.", "Four ropes held.", "Five."];
  const TAB = "<w:r><w:tab/></w:r>";
  const at = (k: number): { id: string } => ({ id: `1111000${k}` });
  const file = word(lines.map((t, k) => para(k === 3 ? run("Four") + TAB + run("ropes held.") : run(t), at(k))).join(""));
  const base = await cut(file, [{ at: 1 }, { at: 3 }]);
  if (!base.ok) throw new Error("no cut");
  const [TWO, FOUR] = [para(run("Two boats left."), at(1)), para(run("Four") + TAB + run("ropes held."), at(3))];
  const read = ["One dark night.", "Three men stayed.", "Five."];
  const cases: readonly (readonly [theirs: string, reads: readonly string[]])[] = [
    // Enter in the one and the other taken out.
    [para(run("Two boats"), at(1)) + para(run(" left.")), [read[0] ?? "", "Two boats", " left.", read[1] ?? "", read[2] ?? ""]],
    // Enter behind a tab, the id with the second part.
    [TWO + para(run("Four") + TAB) + para(run("ropes held."), at(3)), [read[0] ?? "", "Two boats left.", read[1] ?? "", "Four", "ropes held.", read[2] ?? ""]],
    // Backspace that makes the two one, and a word changed in the first.
    [para(run("Two ships left.") + run("Four") + TAB + run("ropes held."), at(1)), [read[0] ?? "", "Two ships left.Fourropes held.", read[1] ?? "", read[2] ?? ""]],
  ];
  for (const [theirs, reads] of cases) expect(linesIn((await joined({ base, theirs: swap(base.file, TWO + FOUR, theirs), now: file })).file)).toEqual(reads);
});

test("Enter in a line with a comment takes the comment, or its end, along, and the next save finds it", async () => {
  const [open = "", close = ""] = commented(5, "|").split("|");
  const file = word(para(run("One."), { id: "11110001" }) + para(run("Two ") + open + run("boats left.") + close, { id: "11110002" }) + para(run("Three."), { id: "11110003" }), { comments: { 5: "Which boats?" } });
  const base = await cutOf(file, "boats");
  const line = /<w:p w14:paraId="11110002">.*?<\/w:p>/u.exec(partOf(base.file))?.[0] ?? "";
  for (const [first, second] of [[run("Two "), open + run("boats left.") + close], [run("Two ") + open + run("boats left."), close]] as const) {
    const parted = await joined({ base, theirs: swap(base.file, line, para(first, { id: "11110002" }) + para(second)), now: file });
    expect((await linesOf(parted.file)).flatMap((l) => l.comments.map((c) => [c.text, c.on.trim()]))).toEqual([["Which boats?", "boats left."]]);
    expect(linesIn(parted.file)).toHaveLength(4);
    const typed = await joined({ base: asKept(parted.cut), theirs: swap(parted.cut.file, "Two ", "Three "), now: parted.file });
    const undone = await joined({ base: asKept(typed.cut), theirs: base.file, now: typed.file });
    expect(linesIn(undone.file)).toEqual(["One.", "Two boats left.", "Three."]);
    expect((await linesOf(undone.file)).flatMap((l) => l.comments.map((c) => c.text))).toEqual(["Which boats?"]);
  }
});

test("the end of a bookmark that stands on a line outside the cut stays there when the two lines round it are made one", async () => {
  const lines = ["One.", "Two boats.", "Three men.", "Four ropes.", "Five."];
  const [start, end] = ['<w:bookmarkStart w:id="7" w:name="M"/>', '<w:bookmarkEnd w:id="7"/>'];
  const file = word(lines.map((t, k) => para(k === 1 ? start + run(t) : k === 2 ? run(t) + end : run(t), { id: `1111000${k}` })).join(""));
  const base = await cut(file, [{ at: 1 }, { at: 3 }]);
  if (!base.ok) throw new Error("no cut");
  // Backspace at the start of the second takes what stands between the two along.
  const theirs = replaced(base.file, DOC, (x) => x.replace(/(<w:p w14:paraId="11110001">.*?)<\/w:p>(.*?)<w:p w14:paraId="11110003">/u, "$1$2"));
  const r = await joined({ base, theirs, now: file });
  expect(linesIn(r.file)).toEqual(["One.", "Two boats.Four ropes.", "Three men.", "Five."]);
  expect(partOf(r.file)).toMatch(/Three men\.<\/w:t><\/w:r><w:bookmarkEnd [^>]*\/><\/w:p>/u);
  expect(partOf(r.file).match(/<w:bookmark/gu)).toHaveLength(2);
});

test("a bookmark that begins on a line outside the cut does not end before it, though the line it ended in goes", async () => {
  const [start, end] = ['<w:bookmarkStart w:id="7" w:name="M"/>', '<w:bookmarkEnd w:id="7"/>'];
  const lines = [run("One."), run("Two boats left the quay."), start + run("Three men."), marked("N", 8, run("Four oars at the wharf.") + end), run("Five.")];
  const file = word(lines.map((x) => para(x)).join(""));
  const base = await cut(file, [{ at: 1 }, { at: 3 }]);
  if (!base.ok) throw new Error("no cut");
  // An editor leaves the end of a bookmark in the line above the one that it takes out; then a word is changed there, and Enter.
  const [above = "", below = ""] = partOf(base.file).match(/<w:p>.*?<\/w:p>/gu) ?? [];
  const theirs = replaced(base.file, DOC, (x) => x.replace(below, "").replace(above, para(run("Two boats")) + para(run(" left the yard.") + end)));
  const r = await joined({ base, theirs, now: file });
  expect(linesIn(r.file)).toEqual(["One.", "Two boats", " left the yard.", "Three men.", "Five."]);
  const at = (mark: string): number => partOf(r.file).indexOf(mark);
  expect([at("<w:bookmarkStart w:id=\"7\"") > 0, at("<w:bookmarkEnd w:id=\"7\"") > at("<w:bookmarkStart w:id=\"7\"")]).toEqual([true, true]);
});

test("the small file that a join gives back has the style and the list that a line names which came into it", async () => {
  const file = word(para(run("Boats for hire."), { props: '<w:pStyle w:val="Title"/>' }) + para(run("Two oars each.")) + para(run("Bring a rope."), { props: ITEM }), { styles: '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style>' });
  const base = await cutOf(file, "Two oars");
  const theirs = replaced(base.file, DOC, (x) => x.replace("<w:body>", `<w:body>${para(run("Boats."), { props: '<w:pStyle w:val="Title"/>' })}`));
  const r = await joined({ base, theirs, now: file });
  expect(partOf(r.file)).toContain('<w:pStyle w:val="Title"/>');
  expect(partOf(r.cut.file)).toContain('<w:pStyle w:val="Title"/>');
  expect(partOf(r.cut.file, "/word/styles.xml")).toContain('w:styleId="Title"');
});
