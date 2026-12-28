// What one side did to a file both sides come from, put onto the other side's.
import { expect, test } from "vitest";
import { forget, join, type Edit, type JoinOptions, type Versions, type WordChange, type WordJoined } from "./index.ts";
import { changed, compared, decided, linesOf, named, NOW, texts } from "./testing/calls.ts";
import { commented, edited, field, HEADING, ITEM, link, marked, noteMark, para, partOf, picture, run, table, tracked, word } from "./testing/word.ts";

async function joined(v: Versions, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join(v, { author: "Ann Teal", date: NOW, ...more });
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

test("where theirs changed nothing, the bytes of now come back, and where now is base, the file reads like theirs", async () => {
  const now = lines(LOFT, GATE);
  expect((await joined({ base, theirs: base, now })).file).toBe(now);
  const theirs = lines("The loft is swept daily.", GATE, TAR);
  const r = await joined({ base, theirs, now: base });
  expect(await texts(r.file)).toEqual(await texts(theirs));
  expect(r.differs).toEqual([]);
});

test("the same words changed by both are a clash that prefer settles for all that stands near them", async () => {
  const [theirs, now] = [lines("The barn is swept daily."), lines("The shed is swept weekly.")];
  const from = lines("The loft is swept weekly.");
  const r = await joined({ base: from, theirs, now });
  expect(await texts(r.file)).toEqual(["The shed is swept weekly."]);
  expect(r.clashes).toMatchObject([{ base: "The loft is swept weekly.", theirs: "The barn is swept daily.", now: "The shed is swept weekly.", stands: "now", line: await named(r.file, "shed") }]);
  const other = await joined({ base: from, theirs, now }, { prefer: "theirs" });
  expect(await texts(other.file)).toEqual(["The barn is swept daily."]);
  expect(other.clashes).toMatchObject([{ stands: "theirs" }]);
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

test("an id that change gave finds its change where the lines read nothing alike, and one join twice is one", async () => {
  const done = await changed(base, [{ remove: await named(base, "gate") }, { after: await named(base, "needles"), text: "Oars, ropes and a lamp." }]);
  const [added] = done.changes.filter((c) => c.kind === "added");
  const r = await joined({ base: done.file, theirs: base, now: done.file }, { only: [added?.id ?? ""] });
  expect(await texts(r.file)).toEqual([LOFT, NEEDLES, TAR]);
  const [theirs, now] = [lines(LOFT, NEEDLES, GATE, "Oars, ropes and a lamp.", TAR), lines(LOFT, NEEDLES, TAR)];
  const once = await joined({ base, theirs, now });
  expect(await texts(once.file)).toEqual([LOFT, NEEDLES, "Oars, ropes and a lamp.", TAR]);
  expect((await joined({ base, theirs, now: once.file })).changes).toEqual([]);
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

test("tracked changes and comments of others in now stay, and those of theirs come under their own author", async () => {
  const now = word(para(run("The loft is swept") + tracked("ins", 5, " well") + run(" weekly.")) + para(run(NEEDLES)));
  const from = word(para(run(LOFT)) + para(run(NEEDLES)));
  const theirs = word(para(run(LOFT)) + para(run("The needles are kept ") + tracked("del", 9, "dry") + tracked("ins", 10, "oiled") + run(".")));
  const r = await joined({ base: from, theirs, now });
  expect(await texts(r.file)).toEqual(["The loft is swept well weekly.", "The needles are kept oiled."]);
  const pending = (await linesOf(r.file)).flatMap((l) => l.pending.map((p) => [p.kind, p.author, p.text]));
  expect(pending).toEqual([["insertion", "Tove Berg", " well"], ["deletion", "Tove Berg", "dry"], ["insertion", "Tove Berg", "oiled"]]);
});

test("a tracked change is taken back by its id", async () => {
  const done = await changed(base, [{ line: await named(base, "swept"), text: "The loft is swept daily." }, { remove: await named(base, "gate") }], { tracked: true });
  const later = (await changed(done.file, [{ line: await named(done.file, "tar"), text: "The tar is kept in the yard." }], { tracked: false })).file;
  const r = await joined({ base: done.file, theirs: base, now: later }, { only: [done.changes[0]?.id ?? ""] });
  expect((await texts(r.file))[0]).toBe(LOFT);
  expect((await linesOf(r.file)).flatMap((l) => l.pending.flatMap((p) => p.text || []))).toEqual([GATE]);
});

test("with tracked, what theirs did stands in the file as revisions, and rejecting them gives now", async () => {
  const theirs = lines("The loft is swept daily.", "The beam is tarred in May.", NEEDLES, GATE);
  const r = await joined({ base, theirs, now: base }, { tracked: true });
  expect(await texts(r.file)).toEqual(await texts(theirs));
  for (const c of r.changes) expect(c.revisions.length).toBeGreaterThan(0);
  expect(partOf(r.file)).toContain('w:author="Ann Teal"');
  const back = await changed(r.file, r.changes.map((c) => ({ reject: c.pending ?? "" })));
  expect(await texts(back.file)).toEqual(await texts(base));
});

test("a struck paragraph goes whole when it is accepted, however its markup is spaced, and its footnote with it", async () => {
  const spaced = (file: Uint8Array): Uint8Array => edited(file, "/word/document.xml", (xml) => xml.replace(/(<w:p>|<\/w:pPr>|<\/w:r>)/gu, "$1\n    "));
  const from = spaced(word(para(run(LOFT)) + para(run(NEEDLES) + noteMark(3), { props: '<w:jc w:val="center"/>' }) + para(run(GATE)), { footnotes: { 3: "Mind the beam." } }));
  const theirs = spaced(word(para(run(LOFT)) + para(run(GATE)), { footnotes: { 3: "Mind the beam." } }));
  const r = await joined({ base: from, theirs, now: from }, { tracked: true });
  const pending = [...new Set((await linesOf(r.file)).flatMap((l) => l.pending.map((p) => p.id)))];
  expect(await texts((await changed(r.file, pending.map((accept) => ({ accept })))).file)).toEqual([LOFT, GATE]);
  expect(await texts((await joined({ base: from, theirs, now: from })).file)).toEqual([LOFT, GATE]);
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

test("a change in a table that stands in a cell comes over", async () => {
  const nested = (fee: string): Uint8Array => word(table([["Boat", "Berth"], ["Tern", "9"]]).replace(/(<w:t[^>]*>)9(<\/w:t><\/w:r><\/w:p>)/u, `$19$2${table([["Fee", fee]])}${para("")}`));
  const r = await joined({ base: nested("27"), theirs: nested("31"), now: nested("27") });
  expect((await texts(r.file)).join("\n")).toContain("| Fee | 31 |");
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

test("comments that theirs put in, took out, wrote anew or moved come over, and now's own stay", async () => {
  const [A, B, C] = [run(LOFT), run(NEEDLES), run(GATE)];
  const from = word(para(commented(1, A)) + para(commented(2, B)) + para(C) + para(run(TAR)), { comments: { 1: "By hand.", 2: "In June." } });
  const theirs = word(para(A) + para(commented(2, B)) + para(commented(7, C)) + para(run(TAR)), { comments: { 2: "In July.", 7: "At nine?" } });
  const now = word(para(commented(1, A)) + para(commented(2, B)) + para(C) + para(commented(7, run(TAR))), { comments: { 1: "By hand.", 2: "In June.", 7: "In the yard." } });
  const r = await joined({ base: from, theirs, now });
  const said = [...partOf(r.file, "/word/comments.xml").matchAll(/<w:t[^>]*>([^<]*)</gu)].map((m) => m[1]);
  expect(said.sort()).toEqual(["At nine?", "In July.", "In the yard."]);
  expect(r.changes.map((c) => [c.kind, c.was, c.now])).toEqual([["uncommented", "By hand.", null], ["reworded", "In June.", "In July."], ["commented", null, "At nine?"]]);
  expect(brief(r.differs)).toEqual([["commented", null, "In the yard."]]);
  const ids = [...partOf(r.file).matchAll(/<w:commentReference w:id="(\d+)"/gu)].map((m) => m[1]);
  expect(new Set(ids).size).toBe(3);
  const only = await joined({ base: from, theirs, now }, { only: [r.changes[2]?.id ?? ""] });
  expect(only.changes.map((c) => c.now)).toEqual(["At nine?"]);
});

test("a list and a footnote come into a file that has neither lists nor notes", async () => {
  const plain = (file: Uint8Array): Uint8Array => edited(edited(file, "/word/_rels/document.xml.rels", (x) => x.replace(/<Relationship [^>]*numbering[^>]*>/u, "")), "/[Content_Types].xml", (x) => x.replace(/<Override [^>]*numbering[^>]*>/u, ""));
  const from = plain(word(para(run(LOFT)) + para(run(NEEDLES))));
  const theirs = word(para(run(LOFT)) + para(run("Dues are paid monthly."), { props: ITEM }) + para(run(NEEDLES) + noteMark(2)), { footnotes: { 2: "Mind the beam." } });
  const r = await joined({ base: from, theirs, now: from });
  expect(await texts(r.file)).toEqual([LOFT, "- ⟨1.⟩ Dues are paid monthly.", `${NEEDLES}[^1]`, "[^1]: Mind the beam."]);
});

test("a value that theirs took from its style is said outright where the style says another in now", async () => {
  const sized = (sz: string): Uint8Array => word(para(`<w:r>${sz}<w:t>${LOFT}</w:t></w:r>`) + para(run(NEEDLES)));
  const from = sized('<w:rPr><w:sz w:val="28"/></w:rPr>');
  const now = edited(from, "/word/styles.xml", (xml) => xml.replace(/<w:rPrDefault>.*?<\/w:rPrDefault>/su, '<w:rPrDefault><w:rPr><w:sz w:val="28"/></w:rPr></w:rPrDefault>'));
  const r = await joined({ base: from, theirs: sized(""), now });
  expect(partOf(r.file)).toMatch(/<w:sz w:val="22"\/><\/w:rPr><w:t[^>]*>The loft/u);
});

test("rows and columns come over, and what now wrote in the table stays", async () => {
  const from = word(table([["Boat", "Berth"], ["Tern", "9"], ["Skiff", "4"]]));
  const theirs = word(table([["Boat", "Berth", "Fee"], ["Tern", "9", "27"], ["Gig", "2", "18"], ["Skiff", "4", "31"]]));
  const now = word(table([["Boat", "Berth"], ["Tern", "11"], ["Skiff", "4"]]));
  const r = await joined({ base: from, theirs, now });
  expect((await texts(r.file)).slice(1)).toEqual(["| Boat | Berth | Fee |", "| Tern | 11 | 27 |", "| Gig | 2 | 18 |", "| Skiff | 4 | 31 |"]);
  expect(r.clashes).toEqual([]);
});

test("a line put in after an empty one that theirs wrote in stands after it", async () => {
  const empty = '<w:p w14:paraId="1A2B3C4D"/>';
  const theirs = word(para(run(LOFT)) + para(run(GATE), { id: "1A2B3C4D" }) + para(run(TAR), { id: "2A2B3C4D" }));
  const from = word(para(run(LOFT)) + empty);
  const r = await joined({ base: from, theirs, now: from });
  expect(await texts(r.file)).toEqual([LOFT, GATE, TAR]);
  expect(partOf(r.file)).not.toMatch(/<w:pPr>(?:(?!<\/w:pPr>).)*<w:sz\b(?:(?!<w:rPr>).)*<\/w:pPr>/u);
});

test("a line that theirs moved is moved with what now wrote in it", async () => {
  const theirs = lines(NEEDLES, GATE, TAR, LOFT);
  const now = lines("The loft is swept daily.", NEEDLES, GATE, TAR);
  const r = await joined({ base, theirs, now });
  expect(await texts(r.file)).toEqual([NEEDLES, GATE, TAR, "The loft is swept daily."]);
  expect(r.changes.map((c) => c.kind)).toEqual(["moved"]);
});

test("a reference shows the number its clause has in the file given back", async () => {
  const clauses = (first: string): string =>
    first + para(marked("_Ref1", 1, run("A berth may not be let.")), { props: ITEM }) + para(run("A breach of clause ") + field("REF _Ref1 \\r \\h", "1") + run(" ends the licence."));
  const r = await joined({ base: word(clauses("")), theirs: word(clauses(para(run("Dues are paid monthly."), { props: ITEM }))), now: word(clauses("")) });
  expect((await texts(r.file)).at(-1)).toContain('"2"');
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

test("in a language written without spaces, both sides change a sentence at two places", async () => {
  const r = await joined({ base: lines("今日は東の空の天気がいいです。"), theirs: lines("今日は東の空の天気がとてもいいです。"), now: lines("明日は東の空の天気がいいです。") });
  expect(await texts(r.file)).toEqual(["明日は東の空の天気がとてもいいです。"]);
  expect(r.clashes).toEqual([]);
});

test("a paragraph that one side cut in two and the other wrote in is cut and has the words", async () => {
  const cut = lines(LOFT, "The needles", "are kept dry.", GATE, TAR);
  const wrote = lines(LOFT, "The new needles are kept very dry.", GATE, TAR);
  for (const [theirs, now] of [[cut, wrote], [wrote, cut]] as const) {
    const r = await joined({ base, theirs, now });
    expect(await texts(r.file)).toEqual([LOFT, "The new needles", "are kept very dry.", GATE, TAR]);
  }
});

test("a tracked change that the two sides decided otherwise is a clash", async () => {
  const from = word(para(run("The ") + tracked("ins", 7, "old ") + run("loft is swept.")));
  const [kept, out] = ["The old loft is swept.", "The loft is swept."];
  for (const [theirs, now] of [[kept, out], [out, kept]] as const) {
    const v = { base: from, theirs: lines(theirs), now: lines(now) };
    const r = await joined(v);
    expect(await texts(r.file)).toEqual([now]);
    expect(r.clashes).toMatchObject([{ stands: "now" }]);
    expect(await texts((await joined(v, { prefer: "theirs" })).file)).toEqual([theirs]);
  }
});

test("words that wait for a yes in now, and that whoever wrote them takes out again, go without a clash", async () => {
  const from = lines("The garden is shared by all, and by their guests.");
  const now = word(para(run("The garden is shared by all") + tracked("ins", 7, ", and by their guests") + run(".")));
  for (const tracks of [true, false]) {
    const r = await joined({ base: from, theirs: lines("The garden is shared by all."), now }, { author: "Tove Berg", tracked: tracks });
    expect(await texts(r.file)).toEqual(["The garden is shared by all."]);
    expect(r.clashes).toEqual([]);
  }
});

test("a row that theirs struck, pending, stands once and is struck by whoever struck it", async () => {
  const from = word(table([["Tern", "9"], ["Skiff", "4"]]));
  const theirs = (await changed(from, [{ remove: await named(from, "Skiff") }], { author: "Lena", tracked: true })).file;
  const r = await joined({ base: from, theirs, now: from }, { tracked: true });
  expect([...partOf(r.file).matchAll(/<w:delText[^>]*>([^<]*)</gu)].map((m) => m[1])).toEqual(["Skiff", "4"]);
  expect(new Set([...partOf(r.file).matchAll(/<w:(?:ins|del) [^>]*w:author="([^"]*)"/gu)].map((m) => m[1]))).toEqual(new Set(["Lena"]));
});

test("what is ticked or picked in the older kind of form field comes over, and is a clash where both picked otherwise", async () => {
  const older = (kind: string, data: string): string =>
    `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="${kind}"/>${data}</w:ffData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> ${kind} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const form = (tick: string, pick: string): Uint8Array =>
    word(
      para(run("Swept: ") + older("FORMCHECKBOX", `<w:checkBox><w:sizeAuto/><w:default w:val="0"/>${tick}</w:checkBox>`)) +
        para(run("Boat: ") + older("FORMDROPDOWN", `<w:ddList>${pick}<w:listEntry w:val="Tern"/><w:listEntry w:val="Skiff"/><w:listEntry w:val="Gig"/></w:ddList>`)),
    );
  const [empty, theirs] = [form("", ""), form("<w:checked/>", '<w:result w:val="1"/>')];
  expect(await texts((await joined({ base: empty, theirs, now: empty })).file)).toEqual(await texts(theirs));
  expect(await texts((await joined({ base: theirs, theirs: empty, now: theirs })).file)).toEqual(await texts(empty));
  const both = await joined({ base: empty, theirs, now: form("", '<w:result w:val="2"/>') });
  expect(await texts(both.file)).toEqual(["Swept: ⟦check box ☒⟧", 'Boat: ⟦field FORMDROPDOWN: "Gig"⟧']);
  expect(both.clashes).toMatchObject([{ stands: "now" }]);
});

test("a comment that one side put on a line or a row keeps it where the other took it out, and is told with the clash", async () => {
  const file = (line: string, cell: string, more = {}): Uint8Array => word(para(line) + para(run(NEEDLES)) + table([["Tern", "9"], [cell, "4"]]), more);
  const from = file(run(LOFT), "Skiff");
  const asked = word(para(commented(3, run(LOFT))) + para(run(NEEDLES)) + table([["Tern", "9"], ["Skiff", "4"]]).replace(run("4"), commented(4, run("4"))), { comments: { 3: "Who does it?", 4: "Since when?" } });
  const without = word(para(run(NEEDLES)) + table([["Tern", "9"]]));
  for (const prefer of ["now", "theirs"] as const)
    for (const [theirs, now, stands] of [[asked, without, "theirs"], [without, asked, "now"]] as const) {
      const r = await joined({ base: from, theirs, now }, { prefer, tracked: false });
      expect((await linesOf(r.file)).filter((l) => !l.text.includes("⟦table")).map((l) => [l.text, l.comments.map((c) => c.text)])).toEqual([[LOFT, ["Who does it?"]], [NEEDLES, []], ["| Tern | 9 |", []], ["| Skiff | 4 |", ["Since when?"]]]);
      expect(r.clashes.map((c) => [c.stands, c.comments]).sort()).toEqual([[stands, ["Since when?"]], [stands, ["Who does it?"]]]);
    }
  const [only] = (await compared(from, asked)).changes.map((c) => c.id);
  const one = await joined({ base: from, theirs: asked, now: without }, { only: [only ?? ""], tracked: false });
  expect((await linesOf(one.file)).flatMap((l) => l.comments.map((c) => [l.text, c.text]))).toEqual([[LOFT, "Who does it?"]]);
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

test("a comment over two lines shrinks to the one that stays, stands on both again when that is taken back, and is never lost", async () => {
  const [start, end] = commented(3, "|").split("|") as [string, string];
  const both = word(para(start + run(LOFT)) + para(run(NEEDLES) + end) + para(run(GATE)), { comments: { 3: "Is all of this right?" } });
  const first = word(para(start + run(LOFT) + end) + para(run(GATE)), { comments: { 3: "Is all of this right?" } });
  const on = async (file: Uint8Array): Promise<unknown> => (await linesOf(file)).flatMap((l) => l.comments.map((c) => [c.id, c.on]));
  for (const [from, to, words] of [[both, first, LOFT], [first, both, `${LOFT}\n${NEEDLES}`]] as const) {
    const direct = await joined({ base: from, theirs: to, now: from }, { tracked: false });
    expect(await texts(direct.file)).toEqual(await texts(to));
    expect(await on(direct.file)).toEqual([["cmt:3", words]]);
    const pending = await joined({ base: from, theirs: to, now: from }, { tracked: true });
    expect(await on(await decided(pending.file, "accept"))).toEqual([["cmt:3", words]]);
    expect(await on(await decided(pending.file, "reject"))).toEqual([["cmt:3", LOFT]]);
  }
});

test("a row that one side put in has a cell for the column that the other put in, once, however often it is joined", async () => {
  const from = word(table([["Boat", "Berth"], ["Tern", "9"], ["Skiff", "4"]]));
  const column = word(table([["Boat", "Fee", "Berth"], ["Tern", "27", "9"], ["Skiff", "31", "4"]]));
  const row = word(table([["Boat", "Berth"], ["Tern", "9"], ["Skiff", "4"], ["Gig", "2"]]));
  const all = ["| Boat | Fee | Berth |", "| Tern | 27 | 9 |", "| Skiff | 31 | 4 |", "| Gig |  | 2 |"];
  for (const [theirs, now] of [[column, row], [row, column]] as const) {
    const r = await joined({ base: from, theirs, now });
    expect((await texts(r.file)).slice(1)).toEqual(all);
    expect((await joined({ base: from, theirs, now: r.file })).file).toBe(r.file);
  }
});

test("a column that theirs took out goes when its tracked change is accepted, and stays when it is rejected", async () => {
  const [from, theirs] = [word(table([["Boat", "Berth"], ["Tern", "9"]])), word(table([["Boat"], ["Tern"]]))];
  const r = await joined({ base: from, theirs, now: from }, { tracked: true });
  expect((await texts(await decided(r.file, "accept"))).slice(1)).toEqual(["| Boat |", "| Tern |"]);
  expect((await texts(await decided(r.file, "reject"))).slice(1)).toEqual(["| Boat | Berth |", "| Tern | 9 |"]);
  expect(r.notes).toMatchObject([{ code: "not_tracked" }]);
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

test("a list comes over with the names its definition is written with", async () => {
  const w15 = "http://schemas.microsoft.com/office/word/2012/wordml";
  const listed = word(para(run(LOFT)) + para(run("Dues are paid monthly."), { props: ITEM.replace('w:val="2"', 'w:val="9"') }));
  const theirs = edited(listed, "/word/numbering.xml", (x) => x.replace(/<w:numbering\b/u, `<w:numbering xmlns:w15="${w15}"`).replaceAll(/<w:abstractNum /gu, '<w:abstractNum w15:restartNumberingAfterBreak="0" ').replace('w:numId="2"', 'w:numId="9"'));
  const r = await joined({ base: lines(LOFT), theirs, now: lines(NEEDLES, LOFT) });
  expect(await texts(r.file)).toEqual([NEEDLES, LOFT, "- ⟨1.⟩ Dues are paid monthly."]);
  expect(partOf(r.file, "/word/numbering.xml")).toMatch(/<w:numbering\b[^>]*xmlns:w15=/u);
});

test("the words of a text box come over beside what now wrote round it", async () => {
  const box = (words: string, before: string): Uint8Array =>
    word(para(`${run(before)}<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>${para(run(words))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`));
  const r = await joined({ base: box("Mind the beam.", "Sign: "), theirs: box("Mind the low beam.", "Sign: "), now: box("Mind the beam.", "New sign: ") });
  expect(partOf(r.file)).toMatch(/New sign: .*Mind the low beam\./su);
  expect(r.clashes).toEqual([]);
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

test("the words that theirs took out of a page head go, and its picture stays", async () => {
  const headed = (words: string, ...more: readonly string[]): Uint8Array =>
    word([LOFT, ...more].map((l) => para(run(l))).join(""), { header: para(picture) + words, image: "<svg/>" });
  const r = await joined({ base: headed(para(run("Boat club"))), theirs: headed(""), now: headed(para(run("Boat club")), GATE) });
  expect(partOf(r.file, "/word/header1.xml")).toBe(partOf(headed(""), "/word/header1.xml"));
  expect(partOf(r.file, "/word/_rels/document.xml.rels").match(/Target="header/gu)).toHaveLength(1);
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

test("a version opened as an edit of another gives what it gives opened anew", async () => {
  const theirs = lines("The loft is swept daily.", NEEDLES, "The beam is tarred in May.", GATE);
  const now = lines(LOFT, "The new needles are kept dry.", GATE, TAR);
  const first = await joined({ base, theirs, now });
  forget();
  for (const file of [first.file, theirs, now, base]) await linesOf(file);
  const again = await joined({ base, theirs, now });
  expect([again.changes, again.differs]).toEqual([first.changes, first.differs]);
  expect(again.file).toEqual(first.file);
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

test("an edit taken back gives the file as it was: its words and looks, tracked changes, and what comments and bookmarks stand on", async () => {
  const words = "We asked three firms, and Heron offered the best cover.";
  const file = word(
    para(run("Cover for the boats"), { props: HEADING, id: "1A2B3C4D" }) +
      para(run("We asked three firms, and ") + marked("_Ref7", 7, commented(3, run("Heron offered the best"))) + run(" cover."), { id: "2A2B3C4D" }) +
      para(run("The ") + tracked("ins", 9, "new ") + run("needles are kept dry."), { id: "3A2B3C4D" }) +
      table([["Boat", "Berth"], ["Tern", "9"]]),
    { comments: { 3: "At which price?" } },
  );
  const [head, line, needles, row] = [await named(file, "Cover for"), await named(file, "three firms"), await named(file, "needles"), await named(file, "Tern")];
  const edits: readonly Edit[][] = [
    [{ line: head, text: "# **Cover for the boats**" }],
    [{ line, text: "Heron offered the best." }],
    [{ line, text: "" }],
    [{ line, text: words.replace("three firms, and Heron", "Heron") }, { line: needles, text: "The new needles are kept in a tin." }],
    [{ remove: line }, { after: row, text: "The oars are oiled." }],
    [{ remove: row }],
  ];
  for (const some of edits)
    for (const how of [true, false]) {
      const { file: after } = await changed(file, some, { tracked: how });
      const back = await joined({ base: after, theirs: file, now: after }, { tracked: false });
      expect(brief((await compared(file, back.file)).changes)).toEqual([]);
      expect(plainly(partOf(back.file))).toBe(plainly(partOf(file)));
    }
});
/** Markup as it is but for how runs of one look are cut, the spaces said to be kept, and the ids of new paragraphs and bookmarks. */
const plainly = (xml: string): string => xml.replace(/ xml:space="preserve"| w14:paraId="[^"]*"|(?<=<w:bookmark\w+) w:id="\d+"/gu, "").replace(/<\/w:t><\/w:r><w:r><w:t>/gu, "");

test("of two comments that read alike, one is taken back", async () => {
  const from = lines("The quay is lit.", "The slip is wet.");
  const done = await changed(from, [
    { comment: await named(from, "quay"), text: "Who says so?" },
    { comment: await named(from, "slip"), text: "Who says so?" },
  ]);
  const r = await joined({ base: done.file, theirs: from, now: done.file }, { only: [done.changes[1]?.id ?? ""] });
  expect((await linesOf(r.file)).map((l) => l.comments.length)).toEqual([1, 0]);
});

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

test("a reference follows its clause directly, or tracked under the caller's name", async () => {
  const see = para(run("See ") + field("REF _Ref1 \\r \\h", "1") + run("."));
  const keys = para(marked("_Ref1", 1, run("Keys")), { props: ITEM });
  const [base, theirs] = [word(keys + see), word(para(run("Ropes"), { props: ITEM }) + keys + see)];
  for (const how of [true, false]) {
    const r = await joined({ base, theirs, now: base }, { tracked: how });
    expect((await texts(r.file)).at(-1)).toBe('See ⟦field REF: "2"⟧.');
    expect(new Set([...partOf(r.file).matchAll(/w:author="([^"]*)"/gu)].map((m) => m[1]))).toEqual(new Set(how ? ["Ann Teal"] : []));
  }
});
