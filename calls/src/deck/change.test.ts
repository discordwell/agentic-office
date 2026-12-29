// Edits of a deck by line and by what a program has as data: what the file given back holds, what the answer says of it,
// and that every other part is the same bytes.
import { expect, test } from "vitest";
import { change, type DeckEdit } from "../index.ts";
import { bytesOf, content, deckOf, harbour, partsOf, shrunk, textBox, title, withPart } from "../testing/deck.ts";
import { BY, changed, differing, lineWith, reading, refusal, said, textsOn } from "../testing/edits.ts";

test("words, looks and new lines go where they are asked, and the answer names each once", async () => {
  const file = harbour();
  const [fees, head, notes] = [await lineWith(file, "Fees rise"), await lineWith(file, "What changes"), await lineWith(file, "Thank the crew")];
  const done = await changed(file, [
    { line: fees.line, text: "• Fees rise by **4%**" },
    { after: fees.line, text: "• The slip stays free" },
    { line: head.line, words: "What changes in May" },
    { line: notes.line, words: "Thank the harbour crew." },
  ]);
  const at = head.text.slice(0, head.text.indexOf(":"));
  expect(said(done)).toEqual([
    { kind: "text", slide: 1, was: `${at}: What changes`, now: `${at}: What changes in May`, edit: 2 },
    { kind: "text", slide: 1, was: "• Fees rise by 3%", now: "• Fees rise by **4%**", edit: 0 },
    { kind: "added", slide: 1, was: null, now: "• The slip stays free", edit: 1 },
    { kind: "text", slide: 1, was: "Thank the crew.", now: "Thank the harbour crew.", edit: 3 },
  ]);
  // The file's properties list the titles of its slides.
  expect(differing(file, done.file)).toEqual(["/docProps/app.xml", "/ppt/notesSlides/notesSlide1.xml", "/ppt/slides/slide1.xml"]);
  expect((await textsOn(done.file, 1)).slice(3, 7)).toEqual(["• Fees rise by **4%**", "• The slip stays free", "  ◦ For boats over 8 m", "• Winter **storage** stays free"]);
});

test("a paragraph below the first level keeps its level when its words change", async () => {
  const file = harbour();
  const done = await changed(file, [{ line: (await lineWith(file, "For boats over")).line, words: "For boats over 9 m" }]);
  expect(said(done)).toEqual([{ kind: "text", slide: 1, was: "  ◦ For boats over 8 m", now: "  ◦ For boats over 9 m", edit: 0 }]);
});

test("words are plain: what notation would read as marks stands as it is given", async () => {
  const file = harbour();
  const words = "5 * 3 | <b> [x] \\ 1. {total}";
  const done = await changed(file, [{ line: (await lineWith(file, "Fees rise")).line, words }, { cell: (await lineWith(file, "Gig")).cells?.[1]?.cell ?? "", value: words }]);
  const { lines } = await reading(done.file);
  expect(lines.map((l) => l.words)).toContain(words);
  expect(partsOf(done.file).get("/ppt/slides/slide2.xml")).toContain("<a:t>5 * 3 | &lt;b&gt; [x] \\ 1. {total}</a:t>");
});

test("words with a line break within a paragraph are taken back as read gives them", async () => {
  const file = withPart(harbour(), "/ppt/slides/slide1.xml", (xml) => xml.replace("<a:t>Fees rise by 3%</a:t></a:r>", '<a:t>Fees</a:t></a:r><a:br/><a:r><a:rPr lang="en-US"/><a:t>rise by 3%</a:t></a:r>'));
  const l = await lineWith(file, "rise by 3%");
  expect(l.words).toBe("Fees\vrise by 3%");
  const done = await changed(file, [{ line: l.line, words: "Fees\vrise by 4%" }]);
  expect((await lineWith(done.file, "rise by 4%")).words).toBe("Fees\vrise by 4%");
});

test("a box's words are its paragraphs: fewer take lines out, more put lines in", async () => {
  const file = harbour();
  const box = await lineWith(file, "content ·");
  const [fewer, more] = [await changed(file, [{ line: box.line, words: "Fees rise by 3%\nNothing else" }]), await changed(file, [{ line: box.line, words: `${box.words}\nOne more` }])];
  expect((await textsOn(fewer.file, 1)).slice(3, 6)).toEqual(["• Fees rise by 3%", "• Nothing else", "notes:"]);
  expect(said(more)).toEqual([{ kind: "added", slide: 1, was: null, now: "• One more", edit: 0 }]);
});

test("a table's row written whole takes other words in its first cell, or in every cell", async () => {
  const file = harbour();
  const { line } = await lineWith(file, "| Gig |");
  for (const text of ["| Long gig | 120 | 124 |", "| Long gig | 130 | 134 |"]) {
    const done = await changed(file, [{ line, text }]);
    expect((await textsOn(done.file, 2)).filter((t) => t.startsWith("|"))).toEqual(["| Boat | 2026 | 2027 |", text, "| Yawl | 180 | 185 |"]);
  }
});

test("a cell takes a value, a table of one column too", async () => {
  const file = harbour();
  const row = await lineWith(file, "Gig");
  const done = await changed(file, [{ cell: row.cells?.[1]?.cell ?? "", value: "125" }]);
  expect(said(done)).toEqual([{ kind: "text", slide: 2, was: "120", now: "125", edit: 0 }]);
  const one = deckOf([{ layout: "Title Only", pieces: [title("Boats"), { kind: "table", name: "T", box: { x: 914400, y: 1828800, w: 3657600, h: 740000 }, rows: [["Boat"], ["Gig"]] }] }]);
  const its = await changed(one, [{ cell: (await lineWith(one, "Gig")).cells?.[0]?.cell ?? "", value: "Yawl" }]);
  expect(said(its)).toEqual([{ kind: "text", slide: 1, was: "Gig", now: "Yawl", edit: 0 }]);
});

test("a chart takes figures, in the chart and in the workbook packed in it", async () => {
  const file = harbour();
  const line = (await reading(file)).lines.find((l) => l.chart !== undefined);
  const series = [{ name: "Boats", values: [12, -30.5, 51] }, { name: "Crew", values: [4, null, 6] }];
  const done = await changed(file, [{ chart: line?.line ?? "", title: "Boats and crew", series }]);
  expect((await reading(done.file)).lines.find((l) => l.chart !== undefined)?.chart).toMatchObject({ title: "Boats and crew", categories: ["Q1", "Q2", "Q3"], series });
  expect(done.changes.map((c) => c.edit)).toEqual(done.changes.map(() => 0));
  expect(differing(file, done.file)).toEqual(expect.arrayContaining(["/ppt/charts/chart1.xml"]));
});

test("a box moves to a place in points", async () => {
  const file = harbour();
  const done = await changed(file, [{ line: (await lineWith(file, "Counted at")).line, box: [100, 400, 300, 50] }]);
  expect((await lineWith(done.file, "Counted at")).box?.map(Math.round)).toEqual([100, 400, 300, 50]);
  expect(done.changes).toHaveLength(1);
});

test("a slide like another one goes where it is asked with its own words, before the slide it is like too, and that one stays itself", async () => {
  const file = harbour();
  const { facts } = await reading(file);
  const [first, , third] = facts.slides;
  const head = await lineWith(file, "Visitors");
  const done = await changed(file, [{ like: third?.line ?? "", after: null, edits: [{ line: head.line, words: "Visitors in May" }] }]);
  const now = (await reading(done.file)).facts.slides;
  expect(now.map((s) => s.title)).toEqual(["Visitors in May", "What changes", "Fees by boat", "Visitors"]);
  expect(now.slice(1).map((s) => s.slideId)).toEqual(facts.slides.map((s) => s.slideId));
  // It is of the section it goes into.
  expect(now[0]?.section).toBe(first?.section);
  expect(new Set(done.changes.map((c) => `${c.kind} ${c.slide} ${c.edit}`))).toEqual(new Set(["added 1 0"]));
});

test("slides move and go, and a moved one's lines stay as they were, spaces at their ends too", async () => {
  const file = deckOf(["One ", "Two", "Three"].map((t) => ({ layout: "Title and Content", pieces: [title(t), content(["Kept as it is  "])] }) as const));
  const { facts } = await reading(file);
  const [one, two, three] = facts.slides.map((s) => s.line);
  const moved = await changed(file, [{ move: one ?? "", after: three ?? "" }]);
  expect(said(moved)).toMatchObject([{ kind: "moved", slide: 3, edit: 0 }]);
  expect((await reading(moved.file)).facts.slides.map((s) => s.title?.trim())).toEqual(["Two", "Three", "One"]);
  const gone = await changed(file, [{ remove: two ?? "" }]);
  expect((await reading(gone.file)).facts.slides.map((s) => s.title?.trim())).toEqual(["One", "Three"]);
  expect(new Set(gone.changes.map((c) => `${c.kind} ${c.edit}`))).toEqual(new Set(["removed 0"]));
});

test("in a numbered list a line taken out is told as gone, and the numbers after it as what follows", async () => {
  const numbered = (xml: string): string => xml.replaceAll("<a:pPr", '<a:pPr marL="457200" indent="-457200"').replace(/<a:pPr([^>]*)\/>|<a:pPr([^>]*)>/gu, (_, a: string | undefined, b: string | undefined) => (a !== undefined ? `<a:pPr${a}><a:buAutoNum type="arabicPeriod"/></a:pPr>` : `<a:pPr${b}><a:buAutoNum type="arabicPeriod"/>`)).replace(/<a:p><a:r>/gu, '<a:p><a:pPr marL="457200" indent="-457200"><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r>');
  const file = withPart(deckOf([{ layout: "Title and Content", pieces: [content(["Moor", "Pay", "Sail"])] }]), "/ppt/slides/slide1.xml", numbered);
  const done = await changed(file, [{ remove: (await lineWith(file, "Pay")).line }]);
  expect(said(done)).toEqual([
    { kind: "removed", slide: 1, was: "2. Pay", now: null, edit: 0 },
  ]);
});

test("notes take words where their slide's notes have no place for any", async () => {
  const bare = withPart(harbour(), "/ppt/notesSlides/notesSlide1.xml", (xml) => xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*type="body"[\s\S]*?<\/p:sp>/u, ""));
  const notes = (await reading(bare)).lines.find((l) => l.kind === "notes");
  const done = await changed(bare, [{ line: notes?.line ?? "", words: "Say why.\nThank the crew." }]);
  expect((await reading(done.file)).lines.filter((l) => l.part === "notes" && l.slide === 1).map((l) => l.text)).toEqual(["notes:", "Say why.", "Thank the crew."]);
});

test("words that a line's end in the XML parts can be replaced", async () => {
  const file = withPart(harbour(), "/ppt/slides/slide1.xml", (xml) => xml.replace("What changes", "What\nchanges"));
  const done = await changed(file, [{ line: (await lineWith(file, "What changes")).line, words: "What stays" }]);
  expect((await lineWith(done.file, "What stays")).words).toBe("What stays");
});

test("a text that leaves out a box's place and looks changes its words alone", async () => {
  const file = deckOf([{ layout: "Title Only", pieces: [title("Berths"), textBox("Red", 3, "North quay", { color: { rgb: "C00000" }, size: 30 })] }]);
  const done = await changed(file, [{ line: (await lineWith(file, "North quay")).line, text: "text box: South quay" }]);
  expect(said(done)).toEqual([
    { kind: "text", slide: 1, was: "text box · x 1.00 y 3.00 w 7.00 h 0.60 · text 30 pt · words C00000: North quay", now: "text box · x 1.00 y 3.00 w 7.00 h 0.60 · text 30 pt · words C00000: South quay", edit: 0 },
  ]);
});

test("an edit that cannot be made is refused by its place, all or nothing unless the call says otherwise", async () => {
  const file = harbour();
  const fees = await lineWith(file, "Fees rise");
  const edits: DeckEdit[] = [{ line: fees.line, words: "Fees fall" }, { line: "zzzzzz", words: "x" }, { cell: fees.line, value: "x" }];
  expect(await refusal(file, edits)).toEqual([
    { edit: 1, code: "line_unknown", said: "The file has no line zzzzzz." },
    { edit: 2, code: "cell_unknown", said: `The file has no cell ${fees.line}.` },
  ]);
  const some = await changed(file, edits, { allOrNothing: false });
  expect([some.changes.map((c) => c.edit), some.refused.map((r) => r.edit)]).toEqual([[0], [1, 2]]);
  expect(await refusal(file, [{ line: fees.line, words: "a" }, { line: fees.line, words: "b" }])).toMatchObject([{ edit: 1, code: "line_named_twice" }]);
  expect(await refusal(file, [{ remove: (await lineWith(file, "content ·")).line }, { line: fees.line, words: "b" }])).toMatchObject([{ edit: 1, code: "line_removed" }]);
});

test("no edits, and edits that ask for what stands there, give back the bytes given", async () => {
  const file = harbour();
  expect((await changed(file, [])).file).toBe(file);
  const same = await changed(file, [{ line: (await lineWith(file, "Fees rise")).line, text: "• Fees rise by 3%" }]);
  expect(same.file).toBe(file);
  expect(same.notes).toMatchObject([{ code: "nothing_to_change" }]);
});

/** A table 4 in wide whose rows and columns differ in size, in a frame of another height than theirs, each column with its id. */
const uneven = (): Uint8Array =>
  withPart(harbour(), "/ppt/slides/slide2.xml", (xml) => {
    const id = (n: number): string => `<a:extLst><a:ext uri="{9D8B030D-6E8A-4147-A177-3AD203B41FA5}"><a16:colId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="${n}"/></a:ext></a:extLst>`;
    const [widths, heights] = [[914400, 1828800, 914400], [700000, 400000, 900000]];
    let [w, h] = [0, 0];
    return xml
      .replace(/<a:gridCol w="\d+"\/>/gu, () => `<a:gridCol w="${widths[w]}">${id(++w)}</a:gridCol>`)
      .replace(/<a:tr h="\d+">/gu, () => `<a:tr h="${heights[h++]}">`)
      .replace(/(<p:xfrm><a:off [^>]*\/><a:ext )cx="\d+" cy="\d+"/u, '$1cx="3657600" cy="2500000"');
  });
const tableOf = (file: Uint8Array): { cols: string[]; ids: string[]; rows: string[]; frame: string | undefined } => {
  const xml = partsOf(file).get("/ppt/slides/slide2.xml") ?? "";
  const all = (re: RegExp): string[] => [...xml.matchAll(re)].map((m) => m[1] ?? "");
  return { cols: all(/<a:gridCol w="(\d+)"/gu), ids: all(/a16:colId [^>]*val="(\d+)"/gu), rows: all(/<a:tr h="(\d+)"/gu), frame: /<p:xfrm><a:off [^>]*\/><a:ext ([^>]*)\/>/u.exec(xml)?.[1] };
};

test("a row put in or taken out leaves the other rows' heights, the columns' ids and the frame's own size", async () => {
  const file = uneven();
  const gig = await lineWith(file, "Gig");
  const [more, less] = [await changed(file, [{ after: gig.line, text: "| Skiff | 90 | 95 |" }]), await changed(file, [{ remove: gig.line }])];
  expect(tableOf(more.file)).toEqual({ cols: ["914400", "1828800", "914400"], ids: ["1", "2", "3"], rows: ["700000", "400000", "400000", "900000"], frame: 'cx="3657600" cy="2900000"' });
  expect(tableOf(less.file)).toEqual({ cols: ["914400", "1828800", "914400"], ids: ["1", "2", "3"], rows: ["700000", "900000"], frame: 'cx="3657600" cy="2100000"' });
  expect(more.changes.map((c) => [c.kind, c.now, c.edit ?? "follows"])).toEqual([["added", "| Skiff | 90 | 95 |", 0]]);
});

test("a column put in is as wide as the one beside it, and the others stay as wide as they are", async () => {
  const file = uneven();
  const head = await lineWith(file, "Boat");
  const done = await changed(file, [{ columnAfter: head.cells?.[1]?.cell ?? "", values: ["2026½", "122", "182"] }]);
  expect(tableOf(done.file)).toEqual({ cols: ["914400", "1828800", "1828800", "914400"], ids: ["1", "2", "3"], rows: ["700000", "400000", "900000"], frame: 'cx="5486400" cy="2500000"' });
  expect((await textsOn(done.file, 2)).filter((t) => t.startsWith("|"))).toEqual(["| Boat | 2026 | 2026½ | 2027 |", "| Gig | 120 | 122 | 124 |", "| Yawl | 180 | 182 | 185 |"]);
  const gone = await changed(file, [{ removeColumn: head.cells?.[1]?.cell ?? "" }]);
  expect(tableOf(gone.file)).toEqual({ cols: ["914400", "914400"], ids: ["1", "3"], rows: ["700000", "400000", "900000"], frame: 'cx="1828800" cy="2500000"' });
});

test("a new box leaves the slide's empty places, and a shrunk text its scale", async () => {
  const empty = deckOf([{ layout: "Title and Content", pieces: [title(""), shrunk([], 62)] }]);
  const slide = (await reading(empty)).facts.slides[0]?.line ?? "";
  const done = await changed(empty, [{ after: slide, text: "text box · x 1.00 y 6.40 w 4.00 h 0.50: Counted at the gate" }]);
  expect(done.changes.map((c) => c.kind)).toEqual(["added"]);
  const full = deckOf([{ layout: "Title and Content", pieces: [shrunk(["Fees rise", "Slips stay"], 62)] }]);
  const its = await changed(full, [{ line: (await lineWith(full, "Fees rise")).line, words: "Fees fall" }]);
  expect(partsOf(its.file).get("/ppt/slides/slide1.xml")).toContain('fontScale="62000"');
  expect(its.changes).toHaveLength(1);
});

test("a picture's new image fills its frame and keeps its words, and its caption stays where it stands", async () => {
  const caption = { ...textBox("Caption", 3.6, "The quay in May"), box: { x: 5943600, y: 3291840, w: 1828800, h: 365760 } };
  const file = deckOf([{ layout: "Title Only", pieces: [title("Quay"), { kind: "picture", name: "Quay", box: { x: 5943600, y: 1828800, w: 1828800, h: 1371600 }, media: 0, alt: "Boats" }, caption] }], { media: [{ w: 80, h: 60, bands: ["1F4E79"] }] });
  const tall = deckOf([{ layout: "Title Only", pieces: [{ kind: "picture", name: "Tall", box: { x: 0, y: 0, w: 914400, h: 914400 }, media: 0 }] }], { media: [{ w: 20, h: 60, bands: ["FFC000"] }] });
  const bytes = bytesOf(tall, [...partsOf(tall).keys()].find((n) => n.includes("/media/")) ?? "");
  const line = await lineWith(file, 'picture "Quay"');
  const done = await changed(file, [{ picture: line.line, bytes }]);
  const { lines } = await reading(done.file);
  expect(lines.find((l) => l.text.includes("picture"))?.box).toEqual(line.box);
  expect(lines.map((l) => l.text)).toContain("alt: Boats");
  expect(done.changes.map((c) => c.edit)).toEqual([0]);
});

test("a chart whose values go below zero keeps where its names stand", async () => {
  const file = harbour();
  const line = (await reading(file)).lines.find((l) => l.chart !== undefined);
  const done = await changed(file, [{ chart: line?.line ?? "", series: [{ name: "Boats", values: [-12, 30, 44] }, { name: "Guests", values: [40, 85, 120] }] }]);
  expect(done.changes.map((c) => c.now)).toEqual(['series "Boats": -12 · 30 · 44 · colour accent1']);
});

test("a slide is hidden and shown again, takes another layout, and goes into a section", async () => {
  const file = harbour();
  const slides = (await reading(file)).facts.slides;
  const hidden = await changed(file, [{ slide: slides[0]?.line ?? "", hidden: true }, { slide: slides[1]?.line ?? "", hidden: false }]);
  expect((await reading(hidden.file)).facts.slides.map((s) => s.hidden)).toEqual([true, false, false]);
  expect(hidden.changes.map((c) => [c.kind, c.what, c.edit])).toEqual([["format", "hidden", 0], ["format", "shown", 1]]);
  const moved = await changed(file, [{ move: slides[0]?.line ?? "", section: "Counts" }]);
  expect((await reading(moved.file)).facts.slides.map((s) => [s.title, s.section])).toEqual([["Fees by boat", "Plan"], ["Visitors", "Counts"], ["What changes", "Counts"]]);
  expect(await refusal(file, [{ move: slides[0]?.line ?? "", section: "Nowhere" }, { slide: slides[0]?.line ?? "", layout: "None" }])).toMatchObject([{ code: "section_unknown" }, { code: "layout_unknown" }]);
});

test("plain words keep the bold and the link of the words that stay, and a field", async () => {
  const runs = [{ text: "See " }, { text: "the plan", link: { url: "https://example.org/plan" } }, { text: " for " }, { text: "winter", bold: true }, { text: " berths" }];
  const file = deckOf([{ layout: "Title and Content", pieces: [title("Berths"), content([runs])] }]);
  const done = await changed(file, [{ line: (await lineWith(file, "winter")).line, words: "Look at the plan of 2027 for all winter berths" }]);
  expect(done.changes.map((c) => c.now?.split(": ").at(-1))).toEqual(["Look at [the plan](https://example.org/plan) of 2027 for all **winter** berths"]);
  const foot = withPart(harbour(), "/ppt/slides/slide1.xml", (xml) => xml.replace("<a:t>What changes</a:t></a:r>", '<a:t>Page </a:t></a:r><a:fld id="{5B2B0F0C-3B0D-4C39-9D4E-0A6B6D0C1A11}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld>'));
  const its = await changed(foot, [{ line: (await lineWith(foot, "Page")).line, words: "Sheet ⟦slide number⟧ of three" }]);
  expect(its.changes.map((c) => c.now?.split(": ")[1])).toEqual(["Sheet ⟦slide number⟧ of three"]);
});

test("new words beside a large figure take the look of the words, and the figure keeps its own", async () => {
  const figure = [{ text: "71%", size: 44, color: { rgb: "C00000" } }, { text: " of repairs done in a week", size: 14 }];
  const file = deckOf([{ layout: "Title Only", pieces: [title("Repairs"), { ...textBox("Figure", 3, ""), body: { paras: [{ runs: figure }] } } as ReturnType<typeof textBox>] }]);
  const line = (await lineWith(file, "71%")).line;
  const runsOf = async (words: string): Promise<string[]> => {
    const xml = partsOf((await changed(file, [{ line, words }])).file).get("/ppt/slides/slide1.xml") ?? "";
    return [...xml.matchAll(/<a:rPr[^>]* sz="(\d+)"(?:(?!<a:t>).)*<a:t>([^<]*)/gu)].map(([, size, text]) => `${Number(size) / 100} ${text}`);
  };
  expect(await runsOf("Crews mend most boats")).toEqual(["14 Crews mend most boats"]);
  expect(await runsOf("82% of repairs done in a week")).toEqual(["44 82%", "14  of repairs done in a week"]);
  expect(await runsOf("About 71% of repairs done in a week")).toEqual(["14 About ", "44 71%", "14  of repairs done in a week"]);
});

test("what stands on every slide by its master is a fact of the deck, and takes words and a place, and goes, as a line does", async () => {
  const stamp = (id: number, name: string, y: number, text: string): string => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="${y}"/><a:ext cx="2743200" cy="365760"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
  const file = withPart(harbour(), "/ppt/slideMasters/slideMaster1.xml", (xml) => xml.replace("</p:spTree>", `${stamp(90, "Club", 91_440, "Rowing club")}${stamp(91, "Stamp", 6_400_800, "For members")}</p:spTree>`));
  const { masters } = (await reading(file)).facts;
  expect(masters.map((m) => [m.text, m.words, m.box, m.slides])).toEqual([
    ['text box "Club" · x 1.00 y 0.10 w 3.00 h 0.40: Rowing club', "Rowing club", [72, 7.2, 216, 28.8], [1, 2, 3]],
    ['text box "Stamp" · x 1.00 y 7.00 w 3.00 h 0.40: For members', "For members", [72, 504, 216, 28.8], [1, 2, 3]],
  ]);
  const [club = "", stampLine = ""] = masters.map((m) => m.line);
  const done = await changed(file, [{ line: club, words: "Rowing & sailing <club>" }, { line: club, box: [144, 7.2, 216, 28.8] }, { remove: stampLine }]);
  expect(done.changes.map((c) => [c.kind, c.part, c.slide, c.was, c.now, c.edit])).toEqual([
    ["place", null, null, null, null, 1],
    ["text", null, null, "Rowing club", "Rowing & sailing <club>", 0],
    ["removed", null, null, "Stamp: For members", null, 2],
  ]);
  expect(differing(file, done.file)).toEqual(["/ppt/slideMasters/slideMaster1.xml"]);
  expect((await reading(done.file)).facts.masters.map((m) => m.words)).toEqual(["Rowing & sailing <club>"]);
  expect(await refusal(file, [{ after: club, text: "Since 1880" }])).toMatchObject([{ edit: 0, code: "place_unfit" }]);
});

test("words put into an empty line whose own look is bold and underlined are as they were given", async () => {
  const file = withPart(deckOf([{ layout: "Title and Content", pieces: [title("Fees"), content(["Fees rise by 3%", "Boats pay in May"])] }]), "/ppt/slides/slide1.xml", (xml) =>
    xml.replace(/<a:r>(?:(?!<\/a:r>).)*Boats pay in May<\/a:t><\/a:r>(?:<a:endParaRPr[^>]*\/>)?/su, '<a:endParaRPr lang="en-GB" sz="1400" b="1" u="sng"/>'));
  const empty = (await reading(file)).lines.findLast((l) => l.kind === "paragraph");
  expect(empty?.text).toBe("");
  const after = await changed(file, [{ line: empty?.line ?? "", words: "Gigs pay in June" }]);
  expect((await reading(after.file)).lines.findLast((l) => l.kind === "paragraph")?.text).toBe("• Gigs pay in June");
  expect(partsOf(after.file).get("/ppt/slides/slide1.xml")).toMatch(/<a:rPr[^>]*sz="1400"[^>]*b="0"[^>]*u="none"[^>]*\/?>/u);
});

test("a slide moved behind the first slide of the next section goes into that section, and no other slide changes its own", async () => {
  const file = deckOf(["Ann", "Bay", "Cove", "Dock", "Elm"].map((t) => ({ layout: "Title Only", pieces: [title(t)] })), { sections: [{ name: "Shore", slides: [0, 1] }, { name: "Harbour", slides: [2, 3, 4] }] });
  const slides = (await reading(file)).facts.slides;
  const after = await changed(file, [{ move: slides[1]?.line ?? "", after: slides[2]?.line ?? "" }]);
  expect((await reading(after.file)).facts.slides.map((s) => `${s.title}: ${s.section}`)).toEqual(["Ann: Shore", "Cove: Harbour", "Bay: Harbour", "Dock: Harbour", "Elm: Harbour"]);
});

test("a slide that goes elsewhere stays itself where one like it is put before it", async () => {
  const file = harbour();
  const before = (await reading(file)).facts.slides;
  const [first, second, third] = before.map((s) => s.line);
  const after = await changed(file, [{ move: first ?? "", after: third ?? "" }, { like: first ?? "", after: second ?? "" }]);
  const ids = (await reading(after.file)).lines.filter((l) => l.kind === "slide").map((l) => l.slideId);
  const was = (await reading(file)).lines.filter((l) => l.kind === "slide").map((l) => l.slideId);
  expect([ids[0], ids[2], ids[3]]).toEqual([was[1], was[2], was[0]]);
  expect(was).not.toContain(ids[1]);
});

test("a new slide goes first of all, also in a deck that has none, and the last slide goes only where another comes", async () => {
  const text = '# slide · layout "Title and Content"\ntitle: Opening\ncontent:\n  • Berths\n  • Fees';
  const titles = async (file: Uint8Array): Promise<string[]> => (await reading(file)).facts.slides.map((s) => `${s.title}: ${s.section}`);
  const first = await changed(harbour(), [{ after: null, text }]);
  expect(await titles(first.file)).toEqual(["Opening: Plan", "What changes: Plan", "Fees by boat: Plan", "Visitors: Counts"]);
  const begun = await changed(deckOf([]), [{ after: null, text }]);
  expect((await reading(begun.file)).lines.flatMap((l) => (l.kind === "paragraph" ? [l.text] : []))).toEqual(["• Berths", "• Fees"]);
  const one = deckOf([{ layout: "Title Only", pieces: [title("Alone")] }]);
  const line = (await reading(one)).facts.slides[0]?.line ?? "";
  expect(await refusal(one, [{ remove: line }])).toMatchObject([{ edit: 0, code: "last_slide" }]);
  expect(await titles((await changed(one, [{ remove: line }, { after: null, text }])).file)).toEqual(["Opening: null"]);
  expect(await refusal(one, [{ after: null, text: "• Fees" }])).toMatchObject([{ edit: 0, code: "place_unfit" }]);
});
