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
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["format", 0]]);
  expect((await compared(file, r.file)).changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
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

test("a page has the number that its section counts, where it is known on which page the section starts", async () => {
  const front = '<w:sectPr><w:pgNumType w:fmt="lowerRoman"/></w:sectPr>';
  const plain = word(para(run("Harbour rules")) + heading("Preface") + para("", { props: front }) + para(run("Part one")) + heading("Quays") + para("", { props: '<w:sectPr><w:pgNumType w:start="1"/></w:sectPr>' }) + para(run("End")));
  const file = (await changed(plain, [{ after: await named(plain, "Harbour"), contents: {} }])).file;
  const [preface, part, quays] = await Promise.all(["Preface", "Part one", "Quays"].map((w) => named(file, w)));
  const all = await changed(file, [{ refresh: "contents", pages: { [preface ?? ""]: 2, [part ?? ""]: 5, [quays ?? ""]: 6 } }]);
  expect(numbers(all.file)).toEqual(["ii", "2"]);
  const heads = await changed(file, [{ refresh: "contents", pages: { [preface ?? ""]: 2, [quays ?? ""]: 6 } }]);
  expect([numbers(heads.file), heads.notes.map((n) => n.code)]).toEqual([["ii", ""], ["pages_unknown"]]);
});

test("numbers go into a list that somebody else has pending, and out with it", async () => {
  const file = (await changed(PLAIN, [{ after: await named(PLAIN, "Harbour"), contents: {} }], { tracked: true })).file;
  const pages = Object.fromEntries((await linesOf(file)).filter((l) => l.text.startsWith("#")).map((l, k) => [l.line, k + 1]));
  const r = await changed(file, [{ refresh: "contents", pages }], { author: "Bo Marsh", tracked: false });
  expect(numbers(r.file)).toEqual(["1", "2", "3"]);
  expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(PLAIN));
});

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
