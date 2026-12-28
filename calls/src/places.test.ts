// Places still to be filled in: what read tells of them, and an edit that fills all of one name in the look of their marks.
import { expect, test } from "vitest";
import { compare, read, type Edit, type OpenPlace } from "./index.ts";
import { changed, decided, linesOf, named, refused, texts } from "./testing/calls.ts";
import { control, dated, field, HEADING, link, para, partOf, run, textBox, word } from "./testing/word.ts";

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

test("read tells each place by its name, its mark and what it is, and which brackets may be words", async () => {
  const all = await places(letter);
  expect(all.map((p) => [p.place, p.name, p.mark, p.count, p.sure])).toEqual([
    ["typed", "Client", "[Client]", 5, true],
    ["merge", "Client", "«Client»", 1, true],
    ["typed", "Yard", "«Yard»", 1, true],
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
