// Places still to be filled in: what read tells of them, and an edit that fills all of one name in the look of their marks.
import { expect, test } from "vitest";
import { check, compare, read, type Edit, type OpenPlace } from "./index.ts";
import { changed, decided, linesOf, named, refused, texts } from "./testing/calls.ts";
import { control, dated, field, HEADING, link, older, para, partOf, run, table, textBox, word } from "./testing/word.ts";

const bold = (text: string): string => `<w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r>`;
const letter = word(
  para(run("Hire of a boat to [Client]"), { props: HEADING }) +
    para(run("Dear ") + field("MERGEFIELD Client", "«Client»") + run(", welcome ") + bold("[Client]") + run(" of «Yard» and {client}.")) +
    para(run("The hirer [and any guest] pays [sic] the fee of ") + control(5, run("Fee"), { title: "Fee", hint: true }) + run(" on ") + control(6, run("Pick a day"), { title: "Start", hint: true, kind: dated("d MMMM yyyy") }) + run(", from [Start].")) +
    para(run("Date: ………………  Place: ____________")) +
    para(`<w:r><w:t>Box </w:t></w:r>${textBox(para(run("For [Client]")))}`) +
    para(run("End")),
  { header: para(run("[Client]")), footnotes: { 1: "Paid by [Client]." } },
);
async function places(file: Uint8Array): Promise<readonly OpenPlace[]> {
  const r = await read(file);
  if (!r.ok || r.format !== "word") throw new Error("not read");
  return r.facts.places;
}

test("read tells each place by its name, its mark and what it is, and which marks may be words of the text", async () => {
  const all = await places(letter);
  expect(all.map((p) => [p.place, p.name, p.mark, p.count, p.sure])).toEqual([
    ["typed", "Client", "[Client]", 5, true],
    ["merge", "Client", "«Client»", 1, true],
    ["typed", "Yard", "«Yard»", 1, false],
    ["typed", "client", "{client}", 1, true],
    ["field", "Fee", "Fee", 1, true],
    ["field", "Start", "Pick a day", 1, true],
    ["typed", "and any guest", "[and any guest]", 1, false],
    ["typed", "sic", "[sic]", 1, false],
    ["typed", "Start", "[Start]", 1, true],
    ["typed", "Date", "…………", 1, true],
    ["typed", "Place", "____", 1, true],
  ]);
  expect(all[0]?.lines).toHaveLength(5);
  expect(all[4]?.fields).toEqual((await linesOf(letter)).flatMap((l) => l.fields.filter((f) => f.name === "Fee").map((f) => f.id)));
  expect(await places(word(para(run("The price (net) is 5 &lt; 6 and stands..."))))).toEqual([]);
});

test("a value fills every place of the name, wherever it stands, and keeps the look of its mark", async () => {
  for (const tracked of [false, true]) {
    const r = await changed(letter, [{ place: "client", value: "Tove Berg" }], { tracked });
    expect((await places(r.file)).some((p) => /client/iu.test(p.name))).toBe(false);
    expect((await texts(r.file)).filter((t) => t.includes("Tove Berg"))).toEqual([
      "# Hire of a boat to Tove Berg",
      "Dear Tove Berg, welcome **Tove Berg** of «Yard» and Tove Berg.",
      '⟦text box: "For Tove Berg"⟧',
      "[^1]: Paid by Tove Berg.",
      "[section 1 · header] Tove Berg",
    ]);
    expect(new Set(r.changes.map((c) => c.edit))).toEqual(new Set([0]));
    const said = await compare(letter, r.file);
    expect(said.ok && said.changes.map((c) => c.id).sort()).toEqual(r.changes.map((c) => c.id).sort());
    if (tracked) expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(letter));
  }
});

test("a day fills a field in its pattern and a mark as the document writes one, and dots go by the words before them", async () => {
  const r = await changed(letter, [
    { place: "Start", value: { date: "2027-05-03" } },
    { place: "Date", value: "3 May" },
    { place: "Place", value: "Alder Quay" },
  ]);
  const now = await texts(r.file);
  expect(now[2]).toMatch(/⟦control "3 May 2027"⟧, from \w.*2027\.$/u);
  expect(now[3]).toBe("Date: 3 May  Place: Alder Quay");
});

test("a mark or a line picks among places of one name, and a line that goes is passed over", async () => {
  const [head, dear] = [await named(letter, "Hire"), await named(letter, "Dear")];
  const one = await changed(letter, [{ place: "[Client]", value: "Ann", line: dear }]);
  expect((await texts(one.file))[1]).toBe('Dear ⟦field MERGEFIELD: "«Client»"⟧, welcome **Ann** of «Yard» and {client}.');
  const less = await changed(letter, [{ remove: dear }, { place: "Client", value: "Ann" }, { find: "Hire of", text: "Loan of" }]);
  expect((await texts(less.file))[0]).toBe("# Loan of a boat to Ann");
  expect(less.changes.find((c) => c.oldLine === head)).toMatchObject({ edits: [1, 2] });
});

test("a place that is none, or takes no such value, is refused with those that are open", async () => {
  const why = async (edit: Edit): Promise<unknown[]> => (await refused(letter, [edit])).refused.map((r) => [r.code, r.said]);
  expect(await why({ place: "Boat", value: "Tern" })).toEqual([["place_unknown", expect.stringContaining('"Client", "Yard"')]]);
  expect(await why({ place: "Yard", value: true })).toEqual([["value_unread", expect.stringContaining("words")]]);
  expect(await why({ place: "Start", value: "soon" })).toEqual([["date_unread", expect.stringContaining("2027-03-02")]]);
  const locked = word(para(run("For ") + control(7, run("[Client]"), { title: "Client", hint: true, props: '<w:lock w:val="contentLocked"/>' })));
  expect(await places(locked)).toMatchObject([{ name: "Client", open: false }]);
  expect((await refused(locked, [{ place: "Client", value: "Ann" }])).refused).toMatchObject([{ code: "place_shut" }]);
});

const filled = async (file: Uint8Array, ...edits: readonly Edit[]): Promise<string[]> => texts((await changed(file, edits)).file);
const TAB = "<w:r><w:tab/></w:r>";
const BREAK = "<w:r><w:br/></w:r>";

test("a name stands for every place of it: a field whose hint says it, a mark in a field, an apostrophe or a line's end written otherwise", async () => {
  const file = word(
    para(run("For ") + control(1, run("Client"), { title: "Client", hint: true })) +
      para(run("Dear [Client], ") + control(2, run("[Client] and guests"), { tag: "goog_rdk_1", kind: "" })) +
      para(run("Again ") + control(3, run("Click here"), { title: "Client", hint: true }) + control(4, "", { tag: "goog_rdk_4", kind: "" })) +
      para(run("On ") + older("Text1", "FORMTEXT", "<w:textInput/>", "[Client]")),
  );
  expect((await places(file)).map((p) => [p.place, p.mark, p.count])).toEqual([["field", "Client", 1], ["typed", "[Client]", 3], ["field", "Click here", 1]]);
  expect((await filled(file, { place: "Client", value: "Ann" })).join().match(/Ann/gu)).toHaveLength(5);
  expect(await filled(word(para(run("Dear [Client’s") + BREAK + run("name]"))), { place: "client's name", value: "Ann" })).toEqual(["Dear Ann"]);
});

test("a mark that no edit fills by itself is told as such, and a refusal says what does", async () => {
  const whole = control(2, para(run("of [Client]")) + para(run("and [Yard]")), { title: "Parties", kind: "<w:richText/>" });
  const file = word(whole + para(field("REF _Ref1", "as [Boat] says")) + para(run("End")));
  expect((await places(file)).map((p) => [p.name, p.open])).toEqual([["Client", false], ["Yard", false], ["Boat", false]]);
  const why = async (place: string): Promise<string> => (await refused(file, [{ place, value: "Ann" }])).refused.map((r) => `${r.code} ${r.said}`).join();
  expect(await why("Client")).toMatch(/^place_shut .*\{ field: "fld:/u);
  expect(await why("Boat")).toMatch(/^place_shut .*what a field/u);
});

test("a merge field goes by its code: its name, and a value as its switches write it", async () => {
  const file = word(para(field('MERGEFIELD Client \\* Upper \\b "Mr "', "Mr «Client»") + run(" / ") + field('MERGEFIELD Start \\@ "d MMMM yyyy"', "«Start»") + run(" / ") + field('MERGEFIELD Fee \\# "#,##0.00"', "«Fee»") + run(" / ") + field("MERGEFIELD Yard", "Yard")));
  expect((await places(file)).map((p) => p.name)).toEqual(["Client", "Start", "Fee", "Yard"]);
  expect(await filled(file, { place: "Client", value: "Ann" }, { place: "Start", value: { date: "2027-05-03" } }, { place: "Fee", value: 1234.5 }, { place: "Yard", value: "Quay" })).toEqual(["Mr ANN / 3 May 2027 / 1,234.50 / Quay"]);
});

test("a value has the look of the name in the brackets, and double brackets go with it", async () => {
  expect(await filled(word(para(run("Dear [") + bold("Client") + run("], hello [[Yard]] and {{{Boat}}}"))), { place: "Client", value: "Ann" }, { place: "Yard", value: "Quay" }, { place: "Boat", value: "Tern" })).toEqual(["Dear **Ann**, hello Quay and Tern"]);
});

test("a row of dots or lines goes by the words before it, without a tab, a line's end or a mark, and is none before a page's number", async () => {
  const lines = [run("Name:") + TAB + run("________"), run("By: ____") + BREAK + run("Date: ____"), run("Pay [____] to [Client] before ____ 2027"), run("Dated …………… 2027"), run("Introduction ........ 12"), run("Annex ........ iv"), run("They came .... and left"), run("__________")];
  const file = word(lines.map((x) => para(x)).join(""));
  expect((await places(file)).map((p) => [p.name, p.mark, p.sure])).toEqual([
    ["Name", "____", true], ["By", "____", true], ["Date", "____", true], ["Pay", "[____]", true], ["Client", "[Client]", true], ["before", "____", true], ["Dated", "…………", true], ["They came", "....", false], ["", "____", true],
  ]);
  const now = await filled(file, { place: "Name", value: "Ann" }, { place: "____", value: "signed" }, { place: "[____]", value: "5" });
  expect([now[0], now[2], now[7]]).toEqual(["Name:⇥Ann", "Pay 5 to [Client] before ____ 2027", "signed"]);
});

test("nth picks one of several places that nothing tells apart", async () => {
  const file = word(para(run("Pay [●] on [●] at [●]")) + para(run("and [●]")));
  expect(await filled(file, { place: "[●]", value: "5", nth: 1 }, { place: "●", value: "noon", nth: 3 })).toEqual(["Pay 5 on [●] at noon", "and [●]"]);
  expect((await refused(file, [{ place: "[●]", value: "5", nth: 5 }])).refused).toMatchObject([{ code: "place_unknown", said: expect.stringContaining("4 times") }]);
});

test("each edit is told of the lines it changed, and compare tells lines that are written anew as change does", async () => {
  const two = await changed(word(para(run("One [Client] and [Yard]")) + para(run("Two [Client] [Client]"))), [{ place: "Client", value: "Ann" }, { place: "Yard", value: "Quay" }]);
  expect([two.changes[0]?.edits, two.changes[1]?.edit, two.changes[1]?.edits, two.notes]).toEqual([[0, 1], 0, undefined, []]);
  const address = word(["Dear Sir", "[Client]", "[Address]", "[City]", "Yours"].map((x) => para(run(x))).join(""));
  const r = await changed(address, [{ place: "Client", value: "Ann Teal" }, { place: "Address", value: "Quay 1" }, { place: "City", value: "Oslo" }]);
  const seen = await compare(address, r.file);
  expect(seen.ok && seen.changes.map((c) => [c.kind, c.id])).toEqual(r.changes.map((c) => ["text", c.id]));
});

test("a look that a line has is no place, and brackets are told as places where they read as such", async () => {
  const spaced = '<w:spacing w:before="-120" w:line="-260" w:lineRule="auto"/>';
  const file = word(table([["X"]]).replace(para(run("X")), para(run("Dear [Client]"), { props: spaced })) + para(run("Dear [Client]"), { props: spaced }));
  expect((await places(file)).map((p) => [p.name, p.count])).toEqual([["Client", 2]]);
  expect((await filled(file, { place: "Client", value: "Ann" })).join()).not.toContain("[Client]");
  const sure = async (text: string): Promise<boolean[]> => (await places(word(para(run(text))))).map((p) => p.sure);
  expect(await sure("[day] [fax] [# of days] [E Street] [Signature of Client] {name}")).toEqual([true, true, true, true, true, true]);
  expect(await sure('{"name": "Ann"} { color: red } {% if client %} {{#each boats}} [kg] [signature page follows] [y otros]')).toEqual([false, false, false, false, false, false, false]);
});

test("check and read count the same places", async () => {
  const file = word(para(run("Box ") + textBox(para(run("Name: ______")))) + para(run("Pay [____] to [Client]")) + para(field("MERGEFIELD Yard", "&lt;Yard&gt;")) + para(control(3, "", { tag: "goog_rdk_3", kind: "" }) + run("End")));
  const r = await check(file);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  const held = r.holds.flatMap((h) => (h.kind === "open_place" ? [[h.name, h.mark, h.count]] : []));
  expect(held.sort()).toEqual((await places(file)).map((p) => [p.name, p.mark, p.count]).sort());
  expect(held).toHaveLength(4);
});

test("words of a link that touches the next one change alone, and neither link is written into the other", async () => {
  const links = { rId8: "https://a.example/", rId9: "https://b.example/" };
  for (const inner of [link("rId8", run("DC")) + link("rId9", run("[6]")), link("rId8", run("DC")) + run(".") + link("rId9", run("[6]")) + run("and"), run("strip") + link("rId9", run("[6]"))]) {
    const file = word(para(run("The ") + inner + run(" stands.")), { links });
    for (const tracked of [false, true]) {
      const r = await changed(file, [{ find: "[6]", text: "Net" }], { tracked });
      expect(partOf(r.file).match(/<w:hyperlink [^>]*>/gu)).toEqual(partOf(file).match(/<w:hyperlink [^>]*>/gu));
      if (tracked) expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(file));
    }
  }
});

test("a tracked edit at a link's edge leaves every link as it was when it is rejected, and writes no link into another", async () => {
  const links = { rId8: "https://a.example/", rId9: "https://b.example/" };
  for (const [inner, edit] of [
    [link("rId8", run("old")) + link("rId9", run("site")), { find: "site", text: "" }],
    [link("rId8", run("old")) + link("rId9", run("site")), { find: "site", text: "place" }],
    [link("rId8", run("our [Client")) + run("] x"), { place: "Client", value: "Ann" }],
    [run("the [Cli") + link("rId8", run("ent] of ours")), { place: "Client", value: "Ann" }],
    [link("rId8", run("[Cli")) + link("rId9", run("ent]")), { place: "Client", value: "Ann" }],
    [run("the persons.") + field('HYPERLINK "https://c.example/"', "[5]"), { place: "[5]", value: "Ann" }],
  ] as const) {
    const file = word(para(run("See ") + inner + run(" now")), { links });
    const direct = await changed(file, [edit]);
    const tracked = await changed(file, [edit], { tracked: true });
    expect(tracked.notes).toEqual([]);
    expect(partOf(tracked.file)).not.toMatch(/<w:hyperlink(?:(?!<\/w:hyperlink>).)*<w:hyperlink/su);
    expect(await texts(await decided(tracked.file, "reject"))).toEqual(await texts(file));
    expect(await texts(await decided(tracked.file, "accept"))).toEqual(await texts(direct.file));
  }
});
