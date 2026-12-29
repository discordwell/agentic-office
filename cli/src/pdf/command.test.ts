// The commands that take a PDF, each run on files in a folder as a person has them.
import { existsSync, readFileSync, truncateSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { noted, part, reading, texts, values } from "@agentic-office/calls/pdf/testing/calls";
import { pdf, stream, textField, type Page } from "@agentic-office/calls/pdf/testing/pdf";
import { afterEach, expect, test } from "vitest";
import { removeFolders } from "../testing/page-files.ts";
import { ao, beside, bytesOf, edit, folder, LEASE, page, put } from "./testing/run.ts";

afterEach(removeFolders);

const pageList = (file: string): string[] => folder(file, "page-order.md").split("\n").filter((l) => l.startsWith("{"));
const setPages = (file: string, lines: readonly (string | undefined)[]): void => edit(file, "page-order.md", () => `${lines.join("\n")}\n`);

test("where another program wrote the file, a save writes nothing, and an open brings in what it wrote beside the edits; a value that its box cuts off is handed over once more at the close", async () => {
  const form = (berth: string): Uint8Array => pdf([{ text: [{ at: [72, 100], words: "Name:" }, { at: [72, 140], words: "Berth:" }], on: [{ box: [120, 88, 200, 16], keys: textField("name", "Ann") }, { box: [120, 128, 30, 16], keys: textField("berth", berth) }] }]);
  const file = put({ "Form.pdf": form("4") });
  await ao("open", file);
  edit(file, "fields.md", (t) => t.replace(": Ann", ": Ann Teal"));
  writeFileSync(file, form("7"));
  expect([(await ao("save", file)).exit, Buffer.from(bytesOf(file)).equals(form("7"))]).toEqual([1, true]);
  edit(file, "page-order.md", (t) => `${t}new page\n`);
  expect((await ao("open", file)).text).toContain("Your changes to page-order.md were not kept");
  expect([folder(file, "fields.md"), pageList(file).length]).toEqual([expect.stringMatching(/Name: Ann Teal\n.*Berth: 7\n/u), 1]);
  edit(file, "fields.md", (t) => t.replace(": 7", ": the ninth from the slip, by the old crane"));
  expect([(await ao("save", file)).exit, await values(bytesOf(file))]).toEqual([0, ["Ann Teal", "the ninth from the slip, by the old crane"]]);
  expect([await ao("close", file), existsSync(`${file}.ao`)]).toMatchObject([{ exit: 1, text: expect.stringMatching(/Berth: .* is cut off/u) }, true]);
  expect([(await ao("close", file)).exit, existsSync(`${file}.ao`)]).toEqual([0, false]);
});

test("a save of many lines changed alike tells the first few and counts the rest, and names in one line all that one reason holds back", async () => {
  const berth = (k: number): string => `Berth ${k + 1} is let to nobody`;
  const file = put({ "Berths.pdf": pdf([0, 1].map((p) => ({ text: Array.from({ length: 20 }, (_, k) => ({ at: [72, 90 + 32 * k] as const, words: berth(20 * p + k) })) }))) });
  await ao("open", file);
  for (const path of ["pages/01.md", "pages/02.md"]) edit(file, path, (t) => t.replaceAll("nobody", "Maribel"));
  const { exit, text } = await ao("save", file);
  expect([exit, text.match(/"nobody" is "Maribel" now/gu)?.length, text]).toEqual([0, 12, expect.stringContaining("28 more lines changed like these, on pages 1-2")]);
  edit(file, "notes.md", (t) => `${t}${Array.from({ length: 39 }, (_, k) => `stamp on page 1, bottom right: Seen ${k + 1}.\n`).join("")}stamp on page 1, bottom left: Seen \u{1F642}\n`);
  const held = await ao("save", file);
  expect([held.exit, held.text.match(/together or not at all/gu)?.length, held.text.includes("Seen 39.")]).toEqual([1, 1, true]);
});

const ROTA = pdf([page("Rota one"), { ...page("Rota two", "Keeper"), on: [{ box: [160, 128, 200, 16], keys: textField("keeper", "Tern") }] }, page("Rota three")]);

test("a save puts a PDF's pages in the order of its page list, turned, left out and brought in as the lines say, and names each line that it cannot do", async () => {
  const file = put({ "Lease.pdf": LEASE, "Rota.pdf": ROTA });
  await ao("open", file);
  const [one = "", two = ""] = pageList(file);
  setPages(file, [`${two} · turn right`, 'pages 2-3 of "Rota.pdf"', "new page · A4 · landscape", one, 'all of "Gone.pdf"', 'page 9 of "Rota.pdf"']);
  const save = await ao("save", file);
  expect([save.exit, await texts(bytesOf(file)), await values(bytesOf(file))]).toEqual([1, ["Boats leave at nine.", "Rota two", "Keeper", "Rota three", "Rent rises in May.", "The deposit is two months.", "Keeper"], ["Tern", "Heron"]]);
  expect(pageList(file).map((l) => l.replace(/^\{\w+\} /u, "").split(" · ").slice(1, 3))).toEqual([["A4 landscape", expect.anything()], ["A4 portrait", 'from "Rota.pdf" page 2'], ["A4 portrait", 'from "Rota.pdf" page 3'], ["A4 landscape", "blank"], ["A4 portrait", expect.anything()]]);
  for (const said of ['the field "keeper" of "Rota.pdf" is now "keeper 2"', 'line 5 all of "Gone.pdf": there is no PDF', '"Rota.pdf" has 3 pages, so page 9 is not in it']) expect(save.text).toContain(said);
  edit(file, "pages/04.md", (t) => `${t}The new lines.\n`);
  edit(file, "pages/01.md", (t) => `${t}{50% down, 20% across, 14 pt, red} Not on Sundays.\n`);
  expect([(await ao("save", file, "--close")).exit, (await texts(bytesOf(file))).filter((t) => /new lines|Sundays/u.test(t))]).toEqual([0, ["# Not on Sundays.", "The new lines."]]);
});

test("what a page takes with it when it goes is told: its bookmark, the links to it, and what stood on it", async () => {
  const file = put({ "Teasel.pdf": pdf([{ ...page("One"), on: [{ box: [72, 180, 200, 20], keys: "/Subtype /Link /Dest [{p1} /Fit]" }] }, page("Two of the pages"), page("Three")], { catalog: "/Outlines {o0}", objects: ["<< /Type /Outlines /First {o1} /Last {o1} /Count 1 >>", "<< /Title (Appendix) /Parent {o0} /Dest [{p1} /Fit] >>"] }) });
  await ao("open", file);
  setPages(file, pageList(file).filter((_, k) => k !== 1));
  const save = await ao("save", file);
  expect(save.text).toContain('Taken out: its page 2, 4 words: "Two of the pages".');
  expect(save.text).toContain('Not carried: the bookmark "Appendix" of Teasel.pdf, whose page is not in Teasel.pdf; 1 link of Teasel.pdf to a page that is not in Teasel.pdf.');
  const two = bytesOf(file);
  setPages(file, []);
  const none = await ao("save", file);
  expect([none.exit, none.text, Buffer.from(bytesOf(file)).equals(two)]).toEqual([1, expect.stringContaining("no page is left in it"), true]);
});

const SCAN = stream("/Type /XObject /Subtype /Image /Width 20 /Height 20 /ColorSpace /DeviceGray /BitsPerComponent 8", Array.from({ length: 400 }, (_, i) => String.fromCharCode(i % 20 < 8 && i < 160 ? 20 : 236)).join(""));
const SCANNED: Page = { drawn: "q 595 0 0 842 0 0 cm /Scan Do Q", keys: "/Resources << /Font << /F1 3 0 R >> /XObject << /Scan {o0} >> >>" };

test("the page list calls a page blank only where nothing is on it, and says of a scan how much of it is dark", async () => {
  const file = put({ "Tamsel.pdf": pdf([{}, SCANNED, { on: [{ box: [540, 90, 20, 20], keys: "/Subtype /Text /T (O. Wherry) /Contents (Ask first) /F 28" }] }], { objects: [SCAN] }) });
  await ao("open", file);
  expect(pageList(file).map((l) => l.split(" · ").slice(2).join(" · "))).toEqual(["blank", "no words: a scan, ink on 16% of it", 'no printed words, 1 note ("Ask first")']);
});

test("a signed file keeps its pages and their words, a scan the words of its picture, and the answer says what to do instead", async () => {
  const [signed, scan] = [
    pdf([{ ...page("Rent rises in May."), on: [{ box: [0, 0, 0, 0], keys: "/Subtype /Widget /FT /Sig /T (Approver) /V {o0} /F 132" }] }, page("Two")], { objects: ["<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Rowan Tide) /ByteRange [0 10 20 10] /Contents <00> >>"] }),
    pdf([{ ...SCANNED, ...page("Rent rises in May."), drawn: `${SCANNED.drawn} 3 Tr` }], { objects: [SCAN] }),
  ];
  const file = put({ "Signed.pdf": signed, "Scan.pdf": scan });
  await ao("open", file);
  setPages(file, pageList(file).reverse());
  edit(file, "pages/01.md", (t) => t.replace("May", "June"));
  const save = await ao("save", file);
  expect([save.exit, save.text.match(/ao new "Signed copy\.pdf" --from "Signed\.pdf"/gu)?.length, Buffer.from(bytesOf(file)).equals(signed)]).toEqual([1, 2, true]);
  const other = beside(file, "Scan.pdf");
  await ao("open", other);
  edit(other, "pages/01.md", (t) => t.replace("May", "June"));
  expect([await ao("save", other), Buffer.from(bytesOf(other)).equals(scan)]).toMatchObject([{ exit: 1, text: expect.stringContaining("the page is a picture of its words") }, true]);
});

test("a file its owner locked keeps its lock when its pages change, what is brought in locked with it; what its permissions forbid is refused, and no new file is made from it", async () => {
  // Two pages, "Lychgate keys, sheet one" and "sheet two", locked by qpdf with AES-128 and an owner's password only.
  const locked = (name: string): Uint8Array => bytesOf(join(import.meta.dirname, "../../../engine/service/src/core/pdf/objects/crypt/testing", name));
  const file = put({ "Keys.pdf": locked("aes-pages.pdf"), "Fixed.pdf": locked("aes-no-pages.pdf"), "Lease.pdf": LEASE });
  await ao("open", file);
  setPages(file, [pageList(file)[1], 'page 2 of "Lease.pdf"']);
  expect((await ao("save", file)).exit).toBe(0);
  const now = Buffer.from(bytesOf(file));
  expect([/\/Encrypt \d+ 0 R/u.test(now.toString("latin1")), now.includes("Boats leave")]).toEqual([true, false]);
  await ao("open", file, "--fresh");
  expect([folder(file, "pages/01.md"), folder(file, "pages/02.md")]).toEqual([expect.stringContaining("Lychgate keys, sheet two"), expect.stringContaining("Boats leave at nine.")]);
  edit(file, "pages/02.md", (t) => t.replace("nine", "ten"));
  expect(await ao("save", file)).toMatchObject({ exit: 1, text: expect.stringContaining("encrypted") });
  const fixed = beside(file, "Fixed.pdf");
  await ao("open", fixed);
  setPages(fixed, [pageList(fixed)[0]]);
  expect([await ao("save", fixed), Buffer.from(bytesOf(fixed)).equals(locked("aes-no-pages.pdf"))]).toMatchObject([{ exit: 1, text: expect.stringContaining("the permissions its owner set forbid a change to its pages") }, true]);
  const both = beside(file, "Both.pdf");
  expect([await ao("new", both, "--from", beside(file, "Lease.pdf"), fixed), existsSync(both)]).toMatchObject([{ exit: 2, text: expect.stringContaining("Fixed.pdf is encrypted") }, false]);
});

test("bring takes the notes of another copy as they are, each once however often, one person's alone where asked, and leaves those of a page that is not the file's", async () => {
  const theirs = (y: number, by: string, words: string, more = ""): NonNullable<Page["on"]>[number] => ({ box: [540, y, 20, 20], keys: `/Subtype /Text /T (${by}) /Contents (${words}) /M (D:20260914090500Z) /C [0.45 0.75 1] /F 28 ${more}` });
  const path = page("The towpath floods.", "Two bollards are missing.");
  const first = theirs(90, "Osk Ketteridge", "Since when?", "/NM (k-1)");
  const mine = pdf([{ ...path, on: [first] }, page("Painting starts in spring.")]);
  const file = put({ "Path.pdf": mine, "Copy.pdf": pdf([{ ...path, on: [first, theirs(120, "Nettie Voss", "Since 2029.", "/IRT {m0} /RT /R"), theirs(200, "Lune Press", "A sketch, please.")] }, { ...page("Quite another page"), on: [theirs(90, "Nettie Voss", "Which?")] }]) });
  const copy = beside(file, "Copy.pdf");
  const one = await ao("bring", file, copy, "--author", "Nettie Voss");
  expect([one.exit, one.text, await noted(bytesOf(file)), Buffer.from(bytesOf(file)).subarray(0, mine.length).equals(mine)]).toEqual([0, expect.stringContaining(`the page reads "Quite another page" there where Path.pdf reads "Painting starts in spring."`), ["Since when?", "Since 2029."], true]);
  expect((await ao("bring", file, copy)).text).toContain("Lune Press 1 sticky note on page 1; 2 in Path.pdf already, not doubled");
  expect((await ao("bring", file, copy)).text).toMatch(/^Nothing to bring into Path\.pdf/u);
  const last = part(await reading(bytesOf(file)), "marks").at(-1);
  expect([last?.author, last?.words, last?.date, last?.colour, last?.box]).toEqual(["Lune Press", "A sketch, please.", "2026-09-14T09:05:00Z", "#73bfff", [540, 200, 20, 20]]);
  edit(file, "notes.md", (t) => `${t}on page 1 "towpath": Ours.\n`);
  expect(await ao("bring", file, copy)).toMatchObject({ exit: 1, text: expect.stringContaining("holds edits no save took: notes.md") });
});

test("bring names what it leaves out: a note that reads otherwise here, those of a page that is turned, a signature, and the values of fields", async () => {
  const note = (words: string, id: string, by: string, kind = "/Subtype /Text"): NonNullable<Page["on"]>[number] => ({ box: [540, 90, 20, 20], keys: `${kind} /T (${by}) /NM (${id}) /Contents (${words}) /F 28` });
  const berth = (value: string): NonNullable<Page["on"]>[number] => ({ box: [120, 128, 30, 16], keys: textField("berth", value) });
  const mine = pdf([{ ...page("The towpath floods."), on: [note("Since when?", "k1", "Osk"), berth("4")] }, page("Two")]);
  const file = put({ "Path.pdf": mine, "Copy.pdf": pdf([{ ...page("The towpath floods."), on: [note("Since 2029?", "k1", "Osk"), berth("5"), note("I agree", "k2", "Bo", "/Subtype /Stamp /Name /Signature")] }, { ...page("Two"), keys: "/Rotate 90", on: [note("Turned", "k3", "Bo")] }]) });
  const { exit, text } = await ao("bring", file, beside(file, "Copy.pdf"));
  expect([exit, text.split("\n").filter((l) => l.includes("not brought") || l.includes("left as")).length, Buffer.from(bytesOf(file)).equals(mine)]).toEqual([0, 4, true]);
  for (const said of ['where it reads "Since when?": left as', "the page is turned another way in Path.pdf", "is a signature, which stands for the copy it was given on", 'other values in 1 form field ("berth")']) expect(text).toContain(said);
  expect((await ao("bring", file, beside(file, "Copy.pdf"), "--author", "Ida")).text).toContain('No note of the copies is by "Ida"');
});

test("look draws the pages asked for, as large as asked, of a file that is not open and stays so", async () => {
  const file = put({ "Lease.pdf": LEASE });
  const out = beside(file, "drawn");
  expect((await ao("look", file, "--pages", "2", "--zoom", "2", "--out", out)).text).toMatch(/^Page 2 of the 2 pages of Lease\.pdf, at 1,413 × 2,000 pixels/u);
  const png = readFileSync(join(out, "page-02.png"));
  expect([png.readUInt32BE(16), png.readUInt32BE(20), existsSync(`${file}.ao`)]).toEqual([1413, 2000, false]);
  expect((await ao("look", file, "--pages", "7")).text).toContain("No page 7: Lease.pdf has 2 pages.");
});

test("new makes a PDF of others' pages, all or some of each, turned, in the order given, and makes nothing where one cannot be had", async () => {
  const file = put({ "Lease.pdf": LEASE, "Rota.pdf": ROTA, "talk.pptx": new Uint8Array(10) });
  const [rota, made, none] = [beside(file, "Rota.pdf"), beside(file, "Both.pdf"), beside(file, "None.pdf")];
  expect((await ao("new", made, "--from", `${rota} · pages 3, 1 · turn left`, file)).exit).toBe(0);
  expect([await texts(bytesOf(made)), pageList(made).map((l) => l.split(" · ").slice(1, 3))]).toEqual([
    ["Rota three", "Rota one", "Rent rises in May.", "The deposit is two months.", "Keeper", "Boats leave at nine."],
    [["A4 landscape", 'from "Rota.pdf" page 3'], ["A4 landscape", 'from "Rota.pdf" page 1'], ["A4 portrait", 'from "Lease.pdf" page 1'], ["A4 portrait", 'from "Lease.pdf" page 2']],
  ]);
  for (const [from, why] of [[[`${rota} · pages 7`], "has 3 pages, so page 7 is not in it"], [[beside(file, "talk.pptx")], "needs LibreOffice"], [[], "a new PDF is made of other PDFs' pages"]] as const)
    expect([await ao("new", none, ...(from.length === 0 ? [] : ["--from", ...from])), existsSync(none)]).toMatchObject([{ exit: 2, text: expect.stringContaining(why) }, false]);
});

test("a file that does not open as a PDF is told with why, and gets no folder", async () => {
  const file = put({ "Letter.pdf": new TextEncoder().encode("Dear neighbour,\n"), "Big.pdf": LEASE });
  const big = beside(file, "Big.pdf");
  truncateSync(big, 150_000_001);
  expect([await ao("open", file), await ao("open", big), existsSync(`${file}.ao`)]).toMatchObject([{ exit: 2, text: expect.stringContaining("no %PDF- header") }, { exit: 2, text: expect.stringContaining("it is 150.1 MB, and ao opens a PDF of up to 150 MB") }, false]);
});
