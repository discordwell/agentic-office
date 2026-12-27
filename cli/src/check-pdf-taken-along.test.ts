// ao check on a PDF whose words were taken out from under its black boxes: words beside a box that went with them, and
// words of theirs that the file still says elsewhere, in a bookmark, on another page, in its title or in a note.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, picture, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { appended, lastBody } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** A black box from `x`, `wide` points wide, over a line whose baseline is `down` points from the page's top. */
const box = (x: number, down: number, wide: number): string => `q 0 g ${x} ${792 - down - 4} ${wide} 14 re f Q`;
const line = (down: number, text: string, x = 72): string => words(x, down, text);
const NAME = "Nela Toskin";
/** The lines of a page that nobody touches. */
const REST = [100, 172, 190, 208, 226].map((down, k) => line(down, `${["At ten the boat left the quay", "The tide was falling", "No other boat was near", "The lamp was lit at dusk", "The rope held"][k] ?? ""} with two on board.`));
const OVER = "The mate saw a light to the north and told";
const AFTER = "of it at once.";
/** A page whose third line has a name under a box and words after it, and a line close over it. */
const page = ({ name = "", over = OVER, after = AFTER, shift = 0 }: { readonly name?: string; readonly over?: string; readonly after?: string; readonly shift?: number }): string[] => [
  ...REST,
  ...(over === "" ? [] : [line(130, over)]),
  ...(name === "" ? [] : [line(142, name, 74)]),
  ...(after === "" ? [] : [line(142, after, 140 - shift)]),
  box(72, 142, 62),
];
/** A file of these pages with a bookmark of this title to its first page. */
function marked(title: string, ...pages: readonly string[][]): Uint8Array {
  const bytes = drawnPdf(pages);
  const n = Number(/\/Size (\d+)/u.exec(Buffer.from(bytes).toString("latin1"))?.[1]);
  const catalog = lastBody(bytes, 1).replace(/>>$/u, `/Outlines ${n} 0 R >>`);
  return appended(bytes, [[1, catalog], [n, `<< /Type /Outlines /First ${n + 1} 0 R /Last ${n + 1} 0 R /Count 1 >>`], [n + 1, `<< /Title (${title}) /Parent ${n} 0 R /A << /S /GoTo /D [3 0 R /Fit] >> >>`]]);
}
async function findings(was: Uint8Array, now: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Log.pdf", now), "--against", written("Was.pdf", was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const OLD = drawnPdf([page({ name: NAME })]);

it("names words beside a black box that went with those under it, and what takes out these alone", async () => {
  expect(await findings(OLD, drawnPdf([page({ over: "" })]))).toEqual([
    `- page 1: "The mate saw a light to the north and told" is gone with the words under the black box beside it: nothing covers it, and the page is blank there now. Take the words under the boxes out of the file as it was again, by rectangles that touch no word beside them (PyMuPDF takes out each letter that a rectangle touches: make each a third of a line lower at its top and higher at its foot, and no wider than the words).`,
  ]);
  expect(await findings(OLD, drawnPdf([page({ over: "The mate saw a light", after: "at once." })]))).toEqual([
    expect.stringMatching(/^- page 1: "to the north and told" and "of it" are gone with the words under the black boxes beside them: nothing covers them,/u),
  ]);
});

it("says nothing where the words under the box alone went, though the rest of the line moved up to it", async () => {
  expect(await findings(OLD, drawnPdf([page({})]))).toEqual([]);
  expect(await findings(OLD, drawnPdf([page({ shift: 4 })]))).toEqual([]);
});

it("says nothing of words that a new box covers, or of a line taken out while the words under the box stay", async () => {
  const bars = [...page({ over: "" }), box(72, 130, 200)];
  expect(await findings(OLD, drawnPdf([bars]))).toEqual([]);
  expect((await findings(OLD, drawnPdf([page({ name: NAME, over: "" })]))).join("\n")).not.toContain("beside");
});

it("names a name taken out from under a box that a bookmark or another page still says", async () => {
  const other = [...REST, line(300, `${NAME} signed the log.`)];
  const was = marked(`Statement of ${NAME}`, page({ name: NAME }), other);
  expect(await findings(was, marked(`Statement of ${NAME}`, page({}), other))).toEqual([
    `- page 1: "${NAME}" was taken out from under the black box there, and still stands in the bookmark "Statement of ${NAME}" and on page 2, where everybody reads it. Take it out there too (PyMuPDF: \`toc = doc.get_toc(False)\`, change the title, \`doc.set_toc(toc)\`), or say in your reply that it stands there.`,
  ]);
  expect(await findings(was, marked("Statement of the first witness", page({}), other))).toEqual([expect.stringMatching(/still stands on page 2, where everybody reads it\. Take it out there too, or say in your reply that it stands there\.$/u)]);
  const clean = marked("Statement of the first witness", page({}), REST);
  expect((await findings(was, clean)).filter((l) => l.includes(`"${NAME}" was`))).toEqual([]);
});

it("takes no words drawn by their letters' outlines for a black box, as a printer that writes no text there leaves them", async () => {
  /** Eleven letters L, each a path of its own a point beside the next. */
  const outlined = Array.from({ length: 11 }, (_, k) => {
    const [x, y] = [74 + k * 6, 792 - 142];
    return `q 0 g ${x} ${y} m ${x + 5} ${y} l ${x + 5} ${y + 2} l ${x + 2} ${y + 2} l ${x + 2} ${y + 9} l ${x} ${y + 9} l h f Q`;
  }).join(" ");
  const other = [...REST, line(300, `${NAME} signed the log.`)];
  const first = (last: string): string[] => [...page({}).slice(0, -1), last];
  expect(await findings(drawnPdf([first(line(142, NAME, 74)), other]), drawnPdf([first(outlined), other]))).toEqual([]);
});

it("names a name that the file's title, its XMP metadata, a note or a link's address still says", async () => {
  const pages = (first: string[]): Uint8Array => drawnPdf([first, REST]);
  /** The file with these properties, and with these annotations on its second page. */
  function saying(bytes: Uint8Array, { info = "", catalog = "", annots = [], more = [] }: { readonly info?: string; readonly catalog?: string; readonly annots?: readonly string[]; readonly more?: readonly string[] }): Uint8Array {
    const n = Number(/\/Size (\d+)/u.exec(Buffer.from(bytes).toString("latin1"))?.[1]);
    const added = [`<< ${info} >>`, ...annots, ...more].map((body, k): [number, string] => [n + k, body]);
    const page = lastBody(bytes, 4).replace(/>>$/u, `/Annots [${annots.map((_, k) => `${n + 1 + k} 0 R`).join(" ")}] >>`);
    const out = appended(bytes, [[1, lastBody(bytes, 1).replace(/>>$/u, `${catalog.replaceAll("FIRST", String(n + 1))} >>`)], [4, page], ...added]);
    const text = Buffer.from(out).toString("latin1");
    const trailer = text.lastIndexOf("/Root 1 0 R");
    return new Uint8Array(Buffer.from(`${text.slice(0, trailer)}/Info ${n} 0 R ${text.slice(trailer)}`, "latin1"));
  }
  const still = async (extra: Parameters<typeof saying>[1]): Promise<string[]> => findings(saying(pages(page({ name: NAME })), extra), saying(pages(page({})), extra));
  const line = (at: string, call = ""): string => `- page 1: "${NAME}" was taken out from under the black box there, and still stands ${at}, where anybody can read it. Take it out there too${call === "" ? "" : ` (PyMuPDF: ${call})`}, or say in your reply that it stands there.`;
  expect(await still({ info: `/Title (Statement of ${NAME}) /Keywords (log)` })).toEqual([line("in the file's title", '`doc.set_metadata({**doc.metadata, "title": "…"})`')]);
  const xmp = `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title><rdf:Alt><rdf:li xml:lang="x-default">Statement of ${NAME}</rdf:li></rdf:Alt></dc:title></rdf:Description></rdf:RDF></x:xmpmeta>`;
  expect(await still({ info: "/Title (Statement)", catalog: "/Meta#64ata FIRST 0 R", more: [`<< /Type /Meta#64ata /Sub#74ype /XML /Length ${xmp.length} >>\nstream\n${xmp}\nendstream`] })).toEqual([line("in the file's XMP metadata", "`doc.del_xml_metadata()`")]);
  expect(await still({ annots: [`<< /Type /An#6eot /Sub#74ype /Text /Re#63t [300 600 320 620] /Contents (Ask ${NAME} for the log) /T (Mate) >>`] })).toEqual([line("in a note on page 2")]);
  expect(await still({ annots: ["<< /Type /An#6eot /Sub#74ype /Link /Re#63t [72 600 200 620] /A << /S /URI /URI (mailto:nela.toskin@quay.example) >> >>"] })).toEqual([line("in a link's address on page 2")]);
  expect(await still({ info: "/Title (Statement of the first witness)", annots: ["<< /Type /An#6eot /Sub#74ype /Text /Re#63t [300 600 320 620] /Contents (Ask Nela for the log) /T (Mate) >>"] })).toEqual([]);
});

/** A page with a thick bar under its head and a square before each item; `more`: what is drawn on it last. */
const listed = ({ first = "Tove Berg has the key to the paint store.", head = line(60, "Heron Rowers"), more = [] }: { readonly first?: string; readonly head?: string; readonly more?: readonly string[] }): string[] => [
  head,
  "q 0 g 72 716 460 6 re f Q",
  ...[first, "Whoever comes last shuts the slip.", "Skiffs are washed on the slip.", "Gigs go in after them.", "The key hangs in the loft."].flatMap((text, k) => [`q 0 g 72 ${690 - 18 * k} 6 6 re f Q`, line(102 + 18 * k, text, 90)]),
  ...more,
];
const SECOND = [...REST, line(300, "Heron Rowers and Tove Berg wrote these rules.")];

it("takes no thick rule and no square before an item for a box that withholds words", async () => {
  const was = drawnPdf([listed({}), SECOND]);
  const LOGO = picture(72, 48, 170, 64);
  expect(await findings(was, drawnPdf([listed({ first: "Per Strand has the key to the paint store.", head: LOGO }), SECOND]))).toEqual([]);
  const tint = "q 0.9 0.93 0.97 rg 86 684 300 16 re f Q";
  expect(await findings(was, drawnPdf([listed({ first: "", more: [tint, line(102, "Per Strand has the key to the paint store.", 90)] }), SECOND]))).toEqual([]);
});

it("names words under a new black box and those that went along beside it on a page with such marks too", async () => {
  const was = drawnPdf([listed({}), SECOND]);
  const now = drawnPdf([listed({ first: "", more: [box(90, 102, 46), line(102, "the paint store.", 206)] }), SECOND]);
  expect(await findings(was, now)).toEqual([
    expect.stringMatching(/^- page 1: "has the key to" is gone with the words under the black box beside it: nothing covers it,/u),
    expect.stringMatching(/^- page 1: "Tove Berg" was taken out from under the black box there, and still stands on page 2,/u),
  ]);
});

it("names a name that a page made a picture has under a black box, and none that the picture shows", async () => {
  const [whole, over] = [picture(0, 0, 612, 792), box(90, 102, 46)];
  const taken = async (was: readonly string[], now: readonly string[]): Promise<string[]> => (await findings(drawnPdf([was, SECOND]), drawnPdf([now, SECOND]))).filter((l) => l.includes("taken out"));
  const NAMED = [expect.stringMatching(/^- page 1: "Tove Berg" was taken out from under the black box there, and still stands on page 2,/u)];
  expect(await taken(listed({}), [whole, over])).toEqual(NAMED);
  // The box was drawn over the name before, and is in the picture now.
  expect(await taken(listed({ more: [over] }), [whole])).toEqual(NAMED);
});

it("says nothing of a word beside a black box that another was set in place of", async () => {
  const [was, now] = ["Ask for the key in Ternport, telephone 01632 960 114", "Ask for the key in Oakport, telephone"].map((text) => line(142, text)) as [string, string];
  const phone = box(236, 142, 70);
  expect(await findings(drawnPdf([[...REST, was]]), drawnPdf([[...REST, now, phone]]))).toEqual([]);
  expect(await findings(drawnPdf([[...REST, was]]), drawnPdf([[...REST, line(142, "Ask for the key in"), phone]]))).toEqual([expect.stringMatching(/^- page 1: "Ternport, telephone" is gone with the words under the black box beside it:/u)]);
});
