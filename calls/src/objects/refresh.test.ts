// The lists of contents brought up to date with the pages of a program that has drawn the file.
import { expect, test } from "vitest";
import { changed, compared, decided, linesOf, named, refused, texts } from "../testing/calls.ts";
import { field, HEADING, para, partOf, run, word } from "../testing/word.ts";

const heading = (text: string, id?: string): string => para(run(text), { props: HEADING, ...(id === undefined ? {} : { id }) });
const PLAIN = word(para(run("Harbour rules")) + heading("Quays") + para(run("Boats lie here.")) + heading("Sheds", "0A0B0C0D") + para(run("Tools lie here.")) + heading("Cranes"));
const listed = async (): Promise<Uint8Array> => (await changed(PLAIN, [{ after: await named(PLAIN, "Harbour"), contents: {} }])).file;

/** The numbers the list shows, in the order of its entries. */
const numbers = (file: Uint8Array): string[] => [...partOf(file).matchAll(/PAGEREF \S+ \\h <\/w:instrText><\/w:r><w:r><w:fldChar w:fldCharType="separate"\/><\/w:r>(?:<w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t[^>]*>([^<]*)<\/w:t><\/w:r>)?/gu)].map((m) => m[1] ?? "");
const asks = (file: Uint8Array): boolean => partOf(file).includes("w:dirty");

test("a list takes the pages given for its headings, by line or paragraph, and then asks no more on opening", async () => {
  const file = await listed();
  expect([numbers(file), asks(file)]).toEqual([["", "", ""], true]);
  const pages = { [await named(file, "Quays")]: 2, "0A0B0C0D": 2, [await named(file, "Cranes")]: 11 };
  const r = await changed(file, [{ refresh: "contents", pages }]);
  expect([numbers(r.file), asks(r.file), r.notes]).toEqual([["2", "2", "11"], false, []]);
  expect(r.changes.map((c) => [c.kind, c.edit, c.what])).toEqual([["format", 0, 'page of "Quays" none → 2 · page of "Sheds" none → 2 · page of "Cranes" none → 11']]);
  expect((await compared(file, r.file)).changes.map((c) => [c.id, c.what])).toEqual(r.changes.map((c) => [c.id, c.what]));
  const tracked = await changed(file, [{ refresh: "contents", pages }], { tracked: true });
  expect(numbers(await decided(tracked.file, "accept")).slice(-3)).toEqual(["2", "2", "11"]);
  expect(numbers(await decided(tracked.file, "reject"))).toEqual(["", "", ""]);
});

test("a number that the pages do not prove is not written, and a note names its heading", async () => {
  const file = await listed();
  const [quays, sheds, tools, cranes] = await Promise.all(["Quays", "Sheds", "Tools", "Cranes"].map((w) => named(file, w)));
  if (quays === undefined || sheds === undefined || tools === undefined || cranes === undefined) throw new Error("no such line");
  const open = await changed(file, [{ refresh: "contents", pages: { [quays]: 2, [cranes]: 4 } }]);
  expect([numbers(open.file), asks(open.file)]).toEqual([["2", "", "4"], true]);
  expect(open.notes).toEqual([expect.objectContaining({ code: "pages_unknown", said: expect.stringContaining(sheds) })]);
  // Between two lines on one page every heading is on it.
  expect(numbers((await changed(file, [{ refresh: "contents", pages: { [quays]: 2, [tools]: 2, [cranes]: 4 } }])).file)).toEqual(["2", "2", "4"]);
  // A heading made in the call is on no page that anybody knows.
  const more = await changed(file, [{ after: tools, text: "# Ropes" }, { refresh: "contents", pages: { [quays]: 2, [sheds]: 3, [cranes]: 4 } }]);
  expect(numbers(more.file)).toEqual(["2", "3", "", "4"]);
  expect(more.changes.map((c) => [c.edit, c.now])).toContainEqual([0, "# Ropes"]);
});

/** The numbers a new list over these paragraphs shows with the pages given for some of them, by their w14:paraId. */
async function numbered(paragraphs: string, pages: Readonly<Record<string, number>>): Promise<readonly [numbers: string[], notes: string[]]> {
  const plain = word(para(run("Harbour rules")) + paragraphs);
  const file = (await changed(plain, [{ after: await named(plain, "Harbour"), contents: {} }])).file;
  const r = await changed(file, [{ refresh: "contents", pages }]);
  return [numbers(r.file), r.notes.filter((n) => n.code !== "nothing_to_change").map((n) => n.code)];
}
const section = (props: string, id = "0000000F"): string => para("", { id, props: `<w:sectPr>${props}</w:sectPr>` });
const line = (id: string): string => para(run("Words."), { id });

test("a page has the number that its section counts, where it is known on which page the section starts", async () => {
  const [one, two, front] = [heading("Quays", "00000001"), heading("Sheds", "00000002"), section('<w:pgNumType w:fmt="lowerRoman"/>')];
  const parts = one + front + line("00000003") + two + section('<w:pgNumType w:start="1"/>', "0000000E");
  expect(await numbered(parts, { "00000001": 2, "00000003": 5, "00000002": 6 })).toEqual([["ii", "2"], []]);
  expect(await numbered(parts, { "00000001": 2, "00000002": 6 })).toEqual([["ii", ""], ["pages_unknown"]]);
  // The first section starts on the first page, whichever page is named first.
  expect(await numbered(one + two + section('<w:pgNumType w:start="5"/>'), { "00000001": 3, "00000002": 4 })).toEqual([["7", "8"], []]);
  // A page left blank before one that is to be odd counts, though no page of the drawn file is it.
  expect(await numbered(front + line("00000003") + one + two + section('<w:type w:val="oddPage"/>', "0000000E"), { "00000003": 2, "00000001": 2, "00000002": 3 })).toEqual([["3", "4"], []]);
  // What the page after a count that starts in the middle of one has is not told by any page.
  expect(await numbered(line("00000003") + front + one + two + section('<w:type w:val="continuous"/><w:pgNumType w:start="1"/>', "0000000E"), { "00000003": 1, "00000001": 1, "00000002": 2 })).toEqual([["", ""], ["pages_unknown"]]);
});

test("a heading has the page it stands on in a control and in a cell, and not that of what stands beside it", async () => {
  const control = (inner: string): string => `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const [one, two] = [heading("Quays", "00000001"), heading("Sheds", "00000002")];
  const kept = section("") + control(line("00000003") + one) + two + section('<w:pgNumType w:start="1"/>', "0000000E");
  expect(await numbered(kept, { "00000003": 2, "00000001": 3, "00000002": 5 })).toEqual([["2", "4"], []]);
  const row = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr><w:tc>${line("00000003")}${one}</w:tc><w:tc>${line("00000004")}</w:tc></w:tr></w:tbl>${two}`;
  expect(await numbered(row, { "00000003": 1, "00000004": 1, "00000002": 4 })).toEqual([["", "4"], ["pages_unknown"]]);
});

test("a number of a form that ao does not write stays as it is", async () => {
  const file = word(para(field('TOC \\o "1-3"', "Quays</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>- 4 -"), { props: '<w:pStyle w:val="TOC1"/>' }) + heading("Quays", "00000001") + section('<w:pgNumType w:fmt="numberInDash"/>'));
  const r = await changed(file, [{ refresh: "contents", pages: { "00000001": 5 } }]);
  expect([r.changes, r.notes.map((n) => n.code)]).toEqual([[], ["pages_unknown", "nothing_to_change"]]);
});

test("a tracked call that takes a heading out and refreshes the list tells the pending changes of each", async () => {
  const file = await listed();
  const r = await changed(file, [{ remove: await named(file, "Sheds") }, { refresh: "contents", pages: { [await named(file, "Quays")]: 2, [await named(file, "Cranes")]: 4 } }], { tracked: true });
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["format", 1], ["removed", 0]]);
  const back = await changed(r.file, r.changes.map((c) => ({ reject: c.pending ?? "" })));
  expect(await texts(back.file)).toEqual(await texts(file));
  expect(partOf(back.file)).not.toMatch(/<w:(?:ins|del) /u);
});

test("numbers go into a list that somebody else has pending, and out with it", async () => {
  const file = (await changed(PLAIN, [{ after: await named(PLAIN, "Harbour"), contents: {} }], { tracked: true })).file;
  const pages = Object.fromEntries((await linesOf(file)).filter((l) => l.text.startsWith("#")).map((l, k) => [l.line, k + 1]));
  const r = await changed(file, [{ refresh: "contents", pages }], { author: "Bo Marsh", tracked: false });
  expect(numbers(r.file)).toEqual(["1", "2", "3"]);
  expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(PLAIN));
  // And into one entry of theirs in a list that stands.
  const plain = await listed();
  const theirs = (await changed(plain, [{ line: await named(plain, "Sheds"), text: "# Barns" }, { refresh: "contents", pages: { [await named(plain, "Quays")]: 1, [await named(plain, "Sheds")]: 2, [await named(plain, "Cranes")]: 3 } }], { tracked: true })).file;
  const mine = await changed(theirs, [{ refresh: "contents", pages: { [await named(theirs, "Quays")]: 4, [await named(theirs, "Barns")]: 5, [await named(theirs, "Cranes")]: 6 } }], { author: "Bo Marsh", tracked: false });
  expect(partOf(await decided(mine.file, "reject"))).not.toMatch(/<w:t[^>]*>5</u);
}, 20_000);

test("a file with no list, a page that is none and a line it lacks are refused", async () => {
  expect((await refused(PLAIN, [{ refresh: "contents" }])).refused[0]).toMatchObject({ edit: 0, code: "no_contents" });
  const file = await listed();
  expect((await refused(file, [{ refresh: "contents", pages: { [await named(file, "Quays")]: 0 } }])).refused[0]).toMatchObject({ code: "page_unread" });
  expect((await refused(file, [{ refresh: "contents", pages: { nowhere: 3 } }])).refused[0]).toMatchObject({ code: "line_unknown" });
});

test("compare pairs an entry of one word whose number changed", async () => {
  const entry = (page: string): Uint8Array => word(para(field('TOC \\o "1-3"', `Quays\t${page}`), { props: '<w:pStyle w:val="TOC1"/>' }) + heading("Quays"));
  expect((await compared(entry("1"), entry("4"))).changes.map((c) => c.kind)).toEqual(["text"]);
});
