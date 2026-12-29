// What one side did to a file both sides come from, put onto the other side's.
import { expect, test } from "vitest";
import { forget, join, type Edit, type JoinOptions, type Versions, type WordChange, type WordJoined } from "./index.ts";
import { changed, compared, decided, linesOf, named, NOW, texts } from "./testing/calls.ts";
import { commented, edited, field, HEADING, ITEM, link, marked, noteMark, para, partOf, picture, run, table, tracked, word } from "./testing/word.ts";

async function joined(v: Versions, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join(v, { author: "Ann Teal", now: NOW, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "word") throw new Error(`joined as a ${r.format}`);
  return r;
}
const brief = (changes: readonly WordChange[]): unknown[] => changes.map((c) => [c.kind, c.was, c.now]);
const lines = (...some: readonly string[]): Uint8Array => word(some.map((l) => para(run(l))).join(""));
const [LOFT, NEEDLES, GATE, TAR] = ["The loft is swept weekly.", "The needles are kept dry.", "The gate is shut at dusk.", "The tar is kept outside."] as const;
const base = lines(LOFT, NEEDLES, GATE, TAR);

test("what theirs did comes over and what now did stays, in lines and inside one", async () => {
  const theirs = lines("The loft is swept daily.", NEEDLES, "The beam is tarred in May.", GATE);
  const now = lines("The old loft is swept weekly.", NEEDLES, GATE, TAR, "The oars are oiled.");
  const r = await joined({ base, theirs, now });
  expect(await texts(r.file)).toEqual(["The old loft is swept daily.", NEEDLES, "The beam is tarred in May.", GATE, "The oars are oiled."]);
  expect(r.clashes).toEqual([]);
  expect(brief(r.changes)).toEqual([
    ["text", "The old loft is swept weekly.", "The old loft is swept daily."],
    ["added", null, "The beam is tarred in May."],
    ["removed", TAR, null],
  ]);
  expect(brief(r.differs)).toEqual([
    ["text", "The loft is swept daily.", "The old loft is swept daily."],
    ["added", null, "The oars are oiled."],
  ]);
});

test("words that one side wrote in a line that the other took out stand, and are a clash", async () => {
  const [theirs, now] = [lines(LOFT, NEEDLES, TAR), lines(LOFT, NEEDLES, "The gate is shut at nine.", TAR)];
  const r = await joined({ base, theirs, now });
  expect((await texts(r.file))[2]).toBe("The gate is shut at nine.");
  expect(r.clashes).toMatchObject([{ base: GATE, theirs: null, now: "The gate is shut at nine.", stands: "now" }]);
  expect(await texts((await joined({ base, theirs, now }, { prefer: "theirs" })).file)).toEqual(await texts(now));
  const back = await joined({ base, theirs: now, now: theirs });
  expect(await texts(back.file)).toEqual(await texts(now));
  expect(back.clashes).toMatchObject([{ base: GATE, theirs: "The gate is shut at nine.", now: null, stands: "theirs" }]);
});

test("a change is taken back days later, and all that was written since stays", async () => {
  const done = await changed(base, [
    { line: await named(base, "swept"), text: "The loft is swept daily." },
    { after: await named(base, "needles"), text: "The beam is tarred in May." },
    { remove: await named(base, "tar") },
  ]);
  const later = (await changed(done.file, [{ line: await named(done.file, "loft"), text: "The large loft is swept daily." }])).file;
  const [words, added, gone] = done.changes;
  const back = (id: string | undefined): Promise<WordJoined> => joined({ base: done.file, theirs: base, now: later }, { only: [id ?? ""] });
  expect(await texts((await back(words?.id)).file)).toEqual(["The large loft is swept weekly.", NEEDLES, "The beam is tarred in May.", GATE]);
  expect(await texts((await back(added?.id)).file)).toEqual(["The large loft is swept daily.", NEEDLES, GATE]);
  expect((await texts((await back(gone?.id)).file)).slice(-2)).toEqual([GATE, TAR]);
  const none = await joined({ base: done.file, theirs: base, now: later }, { only: ["zzzzzz", gone?.id ?? ""] });
  expect(none.notes).toMatchObject([{ code: "change_unknown", said: expect.stringContaining("zzzzzz") }]);
  expect(brief(none.changes)).toEqual([["added", null, TAR]]);
});

test("a new line looks as its neighbour does in now, not as the program of theirs writes every line", async () => {
  const lined = (rPr: string, some: readonly string[]): Uint8Array => word(some.map((l) => para(`<w:r>${rPr}<w:t xml:space="preserve">${l}</w:t></w:r>`)).join(""));
  const georgia = '<w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr>';
  const other = '<w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif"/><w:kern w:val="2"/></w:rPr>';
  const theirs = edited(lined(other, [LOFT, NEEDLES, "The beam is tarred in May.", GATE]), "/word/document.xml", (xml) => xml.replace("<w:document ", '<w:document xmlns:v="urn:schemas-microsoft-com:vml" '));
  const r = await joined({ base: lined(georgia, [LOFT, NEEDLES, GATE]), theirs, now: lined(georgia, [LOFT, NEEDLES, GATE]) });
  const [loft, , beam] = await texts(r.file);
  expect(beam?.replace("The beam is tarred in May.", LOFT)).toBe(loft);
  expect(partOf(r.file)).not.toContain("Liberation");
});

test("a new row that another program wrote looks as the rows of now do", async () => {
  const rows = (some: readonly (readonly string[])[], more = ""): string => table(some).replaceAll("</w:tcPr>", `${more}</w:tcPr>`);
  const own = '<w:shd w:val="clear" w:color="auto" w:fill="EEF3FA"/>';
  const from = word(para(run(LOFT)) + rows([["Boat", "Berth"], ["Tern", "9"], ["Skiff", "4"]], own));
  const lines = '<w:tcBorders><w:top w:val="single" w:sz="4" w:color="000000"/></w:tcBorders>';
  const theirs = edited(word(para(run(LOFT)) + rows([["Boat", "Berth"], ["Tern", "9"], ["Gig", ""], ["Skiff", "4"]], `${lines}${own}`)), "/word/document.xml", (xml) => xml.replace("<w:document ", '<w:document xmlns:v="urn:schemas-microsoft-com:vml" '));
  const r = await joined({ base: from, theirs, now: from });
  expect((await texts(r.file))[4]).toMatch(/^\| .*Gig \| .*\|$/u);
  expect(r.changes.map((c) => c.kind)).toEqual(["added"]);
  expect(partOf(r.file)).not.toContain("w:tcBorders");
  expect(partOf(r.file).match(/EEF3FA/gu)).toHaveLength(8);
});

test("looks, a list, a link and a footnote come with the words", async () => {
  const from = word(para(run(LOFT)) + para(run(NEEDLES)) + para(run(GATE)));
  const theirs = word(
    para(`<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">The loft</w:t></w:r>${run(" is swept weekly.")}`, { props: '<w:jc w:val="center"/>' }) +
      para(run(NEEDLES) + noteMark(3), { props: ITEM }) +
      para(link("rIdA", run("The gate")) + run(" is shut at dusk.")),
    { footnotes: { 3: "Mind the beam." }, links: { rIdA: "https://example.org/gate" } },
  );
  const now = word(para(run("The loft is swept weekly, by hand.")) + para(run(NEEDLES)) + para(run(GATE)) + para(run(TAR) + noteMark(3)), { footnotes: { 3: "Another note." } });
  const r = await joined({ base: from, theirs, now });
  const t = await texts(r.file);
  expect(t[0]).toBe("[centered] **The loft** is swept weekly, by hand.");
  expect(t[1]).toMatch(/^- ⟨1\.⟩ The needles are kept dry\.\[\^1\]$/u);
  expect(t[2]).toBe("[The gate](https://example.org/gate) is shut at dusk.");
  expect(t.slice(3)).toEqual([`${TAR}[^2]`, "[^1]: Mind the beam.", "[^2]: Another note."]);
});

test("a value that theirs took from its style is said outright where the style says another in now", async () => {
  const sized = (sz: string): Uint8Array => word(para(`<w:r>${sz}<w:t>${LOFT}</w:t></w:r>`) + para(run(NEEDLES)));
  const from = sized('<w:rPr><w:sz w:val="28"/></w:rPr>');
  const now = edited(from, "/word/styles.xml", (xml) => xml.replace(/<w:rPrDefault>.*?<\/w:rPrDefault>/su, '<w:rPrDefault><w:rPr><w:sz w:val="28"/></w:rPr></w:rPrDefault>'));
  const r = await joined({ base: from, theirs: sized(""), now });
  expect(partOf(r.file)).toMatch(/<w:sz w:val="22"\/><\/w:rPr><w:t[^>]*>The loft/u);
});

test("the paper, a style and a page head come over", async () => {
  const from = word(para(run("Loft rules"), { props: HEADING }) + para(run(LOFT)), { header: para(run("Boat club")) });
  const wide = edited(from, "/word/document.xml", (xml) => xml.replace('w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906"'));
  const large = edited(wide, "/word/styles.xml", (xml) => xml.replace(/(w:styleId="Heading1"[^]*?<w:sz w:val=")\d+/u, "$190"));
  const theirs = edited(large, "/word/header1.xml", (xml) => xml.replace("Boat club", "Rowing club"));
  const now = edited(from, "/word/document.xml", (xml) => xml.replace("weekly", "daily"));
  const r = await joined({ base: from, theirs, now });
  expect(brief((await compared(theirs, r.file)).changes)).toEqual([["text", LOFT, "The loft is swept daily."]]);
});

test("words that both put in stand once, and what one of them wrote on is kept, however often it is joined", async () => {
  const [from, theirs, now] = [lines("Hello"), lines("Hello world"), lines("Hello world, how are you")];
  expect(await texts((await joined({ base: from, theirs, now })).file)).toEqual(["Hello world, how are you"]);
  const [short, clean] = [lines("The loft is swept weekly."), lines("The loft, now clean, is swept weekly.")];
  expect(await texts((await joined({ base: short, theirs: clean, now: lines("The loft, now clean, is swept daily.") })).file)).toEqual(["The loft, now clean, is swept daily."]);
});

test("what somebody wrote in a comment stands where the other side took it out, and of two wordings it is one", async () => {
  const from = word(para(commented(1, run(LOFT))) + para(run(GATE)), { comments: { 1: "By hand?" } });
  const [line] = await linesOf(from);
  const [id, author] = [line?.comments[0]?.id ?? "", line?.comments[0]?.author ?? ""];
  const did = async (e: Edit, by = author): Promise<Uint8Array> => (await changed(from, [e], { author: by, tracked: false })).file;
  const [answers, rewords, deletes, takesOut] = [await did({ answer: id, text: "With a broom." }, "Tove Berg"), await did({ reword: id, text: "By whom?" }), await did({ uncomment: id }), await did({ remove: line?.line ?? "" })];
  const said = async (file: Uint8Array): Promise<unknown> => (await linesOf(file)).flatMap((l) => l.comments.map((c) => [c.text, ...c.answers.map((x) => x.text)]));
  for (const without of [deletes, takesOut])
    for (const [wrote, words, all] of [[answers, "With a broom.", ["By hand?", "With a broom."]], [rewords, "By whom?", ["By whom?"]]] as const)
      for (const [theirs, now, stands] of [[wrote, without, "theirs"], [without, wrote, "now"]] as const) {
        const r = await joined({ base: from, theirs, now }, { tracked: false });
        expect(await texts(r.file)).toEqual([LOFT, GATE]);
        expect(await said(r.file)).toEqual([all]);
        expect(r.clashes.map((c) => [c.stands, c.comments])).toEqual([[stands, [words]]]);
      }
  const other = await did({ reword: id, text: "Since when?" });
  for (const [prefer, stands] of [["now", "Since when?"], ["theirs", "By whom?"]] as const) {
    const r = await joined({ base: from, theirs: rewords, now: other }, { prefer });
    expect(await said(r.file)).toEqual([[stands]]);
    expect(r.clashes).toMatchObject([{ base: "By hand?", theirs: "By whom?", now: "Since when?", stands: prefer, comment: id }]);
  }
});

test("of two page heads that both sides put in, prefer says which stands, and two that say the same are one", async () => {
  const from = lines(LOFT, GATE);
  const headed = (text: string): Uint8Array => word(para(run(LOFT)) + para(run(GATE)), { header: para(run(text)) });
  const v = { base: from, theirs: headed("The sail loft"), now: headed("The rope loft") };
  for (const [prefer, text] of [["now", "The rope loft"], ["theirs", "The sail loft"]] as const) {
    const r = await joined(v, { prefer });
    expect((await texts(r.file)).at(-1)).toContain(text);
    expect(r.clashes).toMatchObject([{ part: "header", base: null, theirs: expect.stringContaining("The sail loft"), now: expect.stringContaining("The rope loft"), stands: prefer }]);
  }
  expect((await joined({ ...v, now: headed("The sail loft") })).clashes).toEqual([]);
});

test("a footnote that one side wrote in is told where the other took out its mark, though that has no footnotes left", async () => {
  const noted = (text: string): Uint8Array => word(para(run(LOFT) + noteMark(1)), { footnotes: { 1: text } });
  const r = await joined({ base: noted("By hand."), theirs: lines(LOFT), now: noted("By hand, with a broom.") });
  expect(await texts(r.file)).toEqual([LOFT]);
  expect(r.clashes).toMatchObject([{ part: "footnotes", theirs: null, now: "[^1]: By hand, with a broom.", stands: "theirs" }]);
});

test("a tracked join names what Word keeps no tracked change of, and one that tracks all has no note", async () => {
  const links = { rId9: "https://club.example/loft" };
  const from = word(para(run("The loft is swept.")));
  const theirs = word(para(run("The ") + link("rId9", run("loft")) + run(" is swept.")), { links });
  expect((await joined({ base: from, theirs, now: from }, { tracked: true })).notes).toMatchObject([{ code: "not_tracked" }]);
  expect((await joined({ base: from, theirs, now: from }, { tracked: false })).notes).toEqual([]);
  expect((await joined({ base, theirs: lines("The loft is swept daily.", GATE), now: base }, { tracked: true })).notes).toEqual([]);
});

test("a paragraph that theirs put in to end a section brings the section", async () => {
  const wide = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>';
  const theirs = word(para(run(LOFT)) + para(run("The plan is on this page."), { props: wide }) + para(run(NEEDLES)));
  const r = await joined({ base: lines(LOFT, NEEDLES), theirs, now: lines(LOFT, NEEDLES, GATE) });
  expect(partOf(r.file)).toMatch(/w:orient="landscape".*The plan is on this page\./su);
  expect(brief(r.differs)).toEqual([["added", null, GATE]]);
});

test("a style's look comes over with the names it is written with", async () => {
  const w14 = "http://schemas.microsoft.com/office/word/2010/wordml";
  const theirs = edited(base, "/word/styles.xml", (x) =>
    x.replace("<w:styles ", `<w:styles xmlns:w14="${w14}" `).replace(/(w:styleId="Normal"[^]*?)(<\/w:style>)/u, '$1<w:rPr><w:sz w:val="26"/><w14:ligatures w14:val="standard"/></w:rPr>$2'),
  );
  const r = await joined({ base, theirs, now: lines(LOFT, NEEDLES, GATE, TAR, "The oars are oiled.") });
  expect(brief(r.differs)).toEqual([["added", null, "The oars are oiled."]]);
  expect(partOf(r.file, "/word/styles.xml")).toMatch(/<w:styles [^>]*xmlns:w14=[^]*<w14:ligatures/u);
});

test("a picture that theirs put another in the place of comes over, though its markup is the same", async () => {
  const shown = (image: string, more = ""): Uint8Array => word(para(run(LOFT)) + para(picture) + more, { image: `<svg xmlns="http://www.w3.org/2000/svg"><title>${image}</title></svg>` });
  const r = await joined({ base: shown("old berth"), theirs: shown("new berth"), now: shown("old berth", para(run(GATE))) });
  expect(r.changes).toMatchObject([{ kind: "format", what: "picture → another picture" }]);
  expect(brief(r.differs)).toEqual([["added", null, GATE]]);
});

test("a footnote or a page head that theirs took out goes, and one that it put in is taken back alone", async () => {
  const noted = (...more: readonly string[]): Uint8Array =>
    word([para(run(LOFT) + noteMark(1)), ...[NEEDLES, ...more].map((l) => para(run(l)))].join(""), { footnotes: { 1: "Mind the beam." }, header: para(run("Boat club")) });
  const [bare, full, later] = [lines(LOFT, NEEDLES), noted(), noted(GATE)];
  const gone = await joined({ base: full, theirs: bare, now: later });
  expect(await texts(gone.file)).toEqual([LOFT, NEEDLES, GATE]);
  expect(gone.clashes).toEqual([]);
  const back = async (words: string): Promise<string[]> => {
    const { id } = (await compared(bare, full)).changes.find((c) => c.now?.includes(words)) ?? { id: "" };
    return texts((await joined({ base: full, theirs: bare, now: later }, { only: [id] })).file);
  };
  expect(await back("Boat club")).toEqual([`${LOFT}[^1]`, NEEDLES, GATE, "[^1]: Mind the beam."]);
  expect(await back("Mind the beam.")).toEqual([LOFT, NEEDLES, GATE, "[section 1 · header] Boat club"]);
});

test("a row of a table that came whole does nothing alone, and a note says which change to name", async () => {
  const theirs = lines(LOFT);
  const from = word(para(run(LOFT)) + table([["Boat", "Berth"], ["Tern", "9"]]));
  const all = (await compared(theirs, from)).changes;
  const id = (words: string): string => all.find((c) => c.now?.includes(words))?.id ?? "";
  const r = await joined({ base: from, theirs, now: from }, { only: [id("Tern")] });
  expect(r.file).toBe(from);
  expect(r.notes).toMatchObject([{ code: "not_alone", said: expect.stringContaining(id("⟦table")) }]);
});

test("what theirs puts in beside words that now made bold is not bold", async () => {
  const now = word(para(`<w:r><w:rPr><w:b/></w:rPr><w:t>The loft</w:t></w:r>${run(" is swept weekly.")}`) + para(run(NEEDLES)));
  const r = await joined({ base: lines(LOFT, NEEDLES), theirs: lines("The loft too is swept weekly.", "The beam is tarred in May.", NEEDLES), now });
  expect(await texts(r.file)).toEqual(["**The loft** too is swept weekly.", "The beam is tarred in May.", NEEDLES]);
});

test("what reads and looks as it did is no change, however it is written", async () => {
  const links = { rId9: "https://club.example/loft" };
  const from = word(para(run('The "loft" is swept by the ')) + para(run("See ") + link("rId9", run("the loft rules")), { props: HEADING }), { links });
  const theirs = word(
    para(`${run("The &quot;lo")}<w:proofErr w:type="spellStart"/>${run("ft&#34; is swept by the ")}`, { props: '<w:spacing w:after="160"/><w:jc w:val="left"/>' }) +
      para(run("See ") + link("rId9", run("the ")) + link("rId9", run("loft rules")), { props: `${HEADING}<w:spacing w:before="360" w:after="80"/>` }),
    { links },
  );
  expect((await compared(from, theirs)).changes).toEqual([]);
  const now = edited(from, "/word/document.xml", (x) => x.replace("See ", "Do see "));
  expect((await joined({ base: from, theirs, now })).file).toBe(now);
});

test("a new line brings all it needs into a file that has none of it: a style, a list, a picture, a link, a footnote and a comment", async () => {
  const line = para(commented(5, run("The plan")) + picture + link("rId9", run(" is here")) + noteMark(1), { props: `<w:pStyle w:val="Notice"/>${ITEM}` });
  const made = word(para(run(LOFT)) + line, { links: { rId9: "https://club.example/plan" }, footnotes: { 1: "Drawn in May." }, comments: { 5: "By whom?" }, image: "<svg/>" });
  const theirs = edited(made, "/word/styles.xml", (x) => x.replace("</w:styles>", '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Notice"><w:name w:val="Notice"/><w:basedOn w:val="Normal"/><w:rPr><w:i/></w:rPr></w:style></w:styles>'));
  const r = await joined({ base: lines(LOFT), theirs, now: lines(NEEDLES, LOFT) });
  expect(brief(r.differs)).toEqual([["added", null, NEEDLES]]);
  expect((await linesOf(r.file)).flatMap((l) => l.comments.map((c) => [c.on, c.text]))).toEqual([["The plan", "By whom?"]]);
});

/** Markup as it is but for how runs of one look are cut, the spaces said to be kept, and the ids of new paragraphs and bookmarks. */
const plainly = (xml: string): string => xml.replace(/ xml:space="preserve"| w14:paraId="[^"]*"|(?<=<w:bookmark\w+) w:id="\d+"/gu, "").replace(/<\/w:t><\/w:r><w:r><w:t>/gu, "");

test("what a colleague proposes of a look, a page's too, comes over as theirs, and goes when it is taken back", async () => {
  const BY_ANNA = 'w:author="Anna Strand" w:date="2026-12-18T10:00:00Z"';
  const page = (right: number, more = ""): string => `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="${right}" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>${more}</w:sectPr>`;
  const file = (look: string, own: string, sect: string): Uint8Array => word(para(run(LOFT)) + `<w:p>${own}<w:r>${look}<w:t>${GATE}</w:t></w:r></w:p>` + para(run(NEEDLES), { props: sect }) + para(run("End")));
  const base = file("", "", page(1440));
  const theirs = file(
    `<w:rPr><w:b/><w:rPrChange w:id="1" ${BY_ANNA}><w:rPr/></w:rPrChange></w:rPr>`,
    `<w:pPr><w:jc w:val="center"/><w:pPrChange w:id="2" ${BY_ANNA}><w:pPr/></w:pPrChange></w:pPr>`,
    page(2000, `<w:sectPrChange w:id="3" ${BY_ANNA}>${page(1440)}</w:sectPrChange>`),
  );
  const proposed = async (f: Uint8Array): Promise<string[]> => (await linesOf(f)).flatMap((l) => l.pending.map((p) => `${p.kind} ${p.author} ${p.date}`)).sort();
  expect(await proposed(theirs)).toHaveLength(3);
  for (const how of [true, false]) {
    const { file: both } = await joined({ base, theirs, now: base }, { tracked: how });
    expect(await proposed(both)).toEqual(await proposed(theirs));
    const back = await joined({ base: theirs, theirs: base, now: both }, { tracked: how });
    expect(partOf(back.file)).not.toContain("Change ");
    expect(partOf(back.file)).toContain('w:right="1440"');
  }
});

test("the number of a clause that was put in or struck as a tracked change is plain again once that is taken back or rejected", async () => {
  const before = word(para(run("Keys"), { props: ITEM }) + para(marked("_Ref1", 1, run("Tar")), { props: ITEM }) + para(run("See rule ") + field("REF _Ref1 \\r \\h", "2") + run(".")) + para(run("End")));
  const keys = await named(before, "Keys");
  for (const edit of [{ after: keys, text: "- Oars" }, { remove: keys }] as const) {
    const { file, changes } = await changed(before, [edit], { tracked: true });
    const [clause] = changes;
    for (const more of [{}, { tracked: true }, { tracked: false }, { only: [clause?.id ?? ""] }]) expect(partOf((await joined({ base: file, theirs: before, now: file }, more)).file)).toBe(partOf(before));
    // Whoever decides it.
    expect(partOf((await changed(file, [{ reject: clause?.pending ?? "" }], { author: "Tove Berg", tracked: true })).file)).toBe(partOf(before));
    // A colleague's comes over with the number as they have it, under their name.
    const theirs = partOf((await joined({ base: before, theirs: file, now: before }, { author: "Tove Berg", tracked: false })).file);
    expect([...theirs.matchAll(/<w:(?:ins|del)\b[^>]*w:author="([^"]*)"/gu)].map((m) => m[1])).toEqual(["Ann Teal", "Ann Teal", "Ann Teal", "Ann Teal"]);
  }
});
