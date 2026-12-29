// Picture files as the pages of a PDF, drawn again and their colours read off, and pictures in print colours that a
// drawing of an office file shows. The files are made up; testing/pictures/README.md says what each holds.
import { appendFileSync, existsSync, readFileSync, readdirSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { box } from "@agentic-office/bench/generator/pptx";
import { deckOf } from "@agentic-office/calls/testing/deck";
import { pdf } from "@agentic-office/calls/pdf/testing/pdf";
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage, partBytes, replaceParts, savePackage } from "@agentic-office/service/core";
import { decodePng, type Pixels } from "@agentic-office/service/core/pdf/projection";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, test } from "vitest";
import { runAo } from "../cli.ts";
import { cannedSoffice, removeCanned } from "../testing/canned-soffice.ts";
import { solidJpeg } from "../testing/jpeg.ts";
import { besides, folderLines, removeFolders } from "../testing/page-files.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

const held = (folder: string, name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, "../testing", folder, name)));
const pageLines = (file: string): string[] => folderLines(file, "page-order.md").flatMap((l) => (l.startsWith("{") ? [l.split(" · ").slice(1, 3).join(" · ")] : []));
const TALLY = pdf([{ text: [{ at: [72, 90], words: "Tally of the crates" }] }]);

const INKS = { red: [220, 30, 30], green: [30, 170, 60], blue: [30, 60, 210], yellow: [240, 210, 30], white: [255, 255, 255], black: [0, 0, 0], pink: [227, 127, 127] };
/** The nearest of these colours at a share of the page across and down. */
function ink(p: Pixels, across: number, down: number): string {
  const at = (Math.floor(down * p.height) * p.width + Math.floor(across * p.width)) * 3;
  const far = (rgb: readonly number[]): number => rgb.reduce((n, v, k) => n + Math.abs(v - (p.rgb[at + k] ?? 0)), 0);
  return Object.entries(INKS).sort((a, b) => far(a[1]) - far(b[1]))[0]?.[0] ?? "";
}
const quarters = (p: Pixels): string => [ink(p, 0.3, 0.3), ink(p, 0.7, 0.3), ink(p, 0.3, 0.7), ink(p, 0.7, 0.7)].join(" ");
const UPRIGHT = "red green blue yellow";
/** A new PDF of these files in this order: what ao said, its page list, and each page drawn. */
async function made(files: Readonly<Record<string, Uint8Array>>) {
  const from = Object.values(besides(files));
  const file = join(dirname(from[0] ?? ""), "made.pdf");
  const said = await runAo(["new", file, "--from", ...from], {});
  expect([said.text, said.exit]).toEqual([said.text, 0]);
  return { ...said, file, pages: await drawn(file) };
}
async function drawn(file: string): Promise<Pixels[]> {
  const out = `${file}.drawn`;
  await runAo(["look", file, "--out", out], {});
  return readdirSync(out).sort().map((n) => decodePng(new Uint8Array(readFileSync(join(out, n)))));
}

test("a photo is a page of its own, upright however the camera was held and inside a margin, a scan goes to the edges of its paper, each JPEG's data stays as it was, and where a photo was taken is left out", async () => {
  const photos = Object.fromEntries(Array.from({ length: 8 }, (_, k) => [`held-${k + 1}.jpg`, held("pictures", `held-${k + 1}.jpg`)]));
  const sheet = held("pictures", "sheet.jpg");
  const { text, file, pages } = await made({ ...photos, "tally.pdf": TALLY, "sheet.jpg": sheet });
  expect(pageLines(file).filter((_, k) => k === 0 || k > 7)).toEqual(['A4 landscape · from "held-1.jpg" 160 × 120 pixels', 'A4 portrait · from "tally.pdf" page 1', 'A4 portrait · from "sheet.jpg" 248 × 351 pixels']);
  expect(pages.map((p, k) => (k === 8 ? "" : quarters(p)))).toEqual([...Array<string>(8).fill(UPRIGHT), "", UPRIGHT]);
  expect([pages[0], pages[9]].map((p) => p && [ink(p, 0.004, 0.003), ink(p, 0.996, 0.997)])).toEqual([["white", "white"], ["red", "yellow"]]);
  const bytes = readFileSync(file);
  expect([bytes.includes(Buffer.from(sheet).subarray(Buffer.from(sheet).indexOf(Buffer.from([0xff, 0xda])))), bytes.includes("Quillcam")]).toEqual([true, false]);
  expect(text).toContain("Not in the PDF: where page 6 was photographed (GPS)");
});

test("a see-through PNG lies on white; an interlaced one, a fax of two pages and a TIFF in strips are read whole", async () => {
  const { pages } = await made(Object.fromEntries(["clear.png", "interlaced.png", "fax.tif", "strips.tif"].map((n) => [n, held("pictures", n)])));
  expect(pages.map(quarters)).toEqual(["pink white white black", UPRIGHT, "black black white white", "black white black white", UPRIGHT]);
});

test("a picture takes the paper asked for, or that of the pages it joins; one cut short is told, and nothing is made of a file that is no picture ao reads", async () => {
  const sheet = held("pictures", "sheet.jpg");
  const files = besides({ "tally.pdf": TALLY, "held.jpg": held("pictures", "held-1.jpg"), "half.jpg": sheet.slice(0, -900), "phone.HEIC": Uint8Array.from("\0\0\0\u0018ftypheic\0\0\0\0mif1heic", (c) => c.charCodeAt(0)) });
  const [tally = "", photo = "", half = "", phone = ""] = Object.values(files);
  const as = (name: string): string => join(dirname(tally), name);
  const paper = async (from: string): Promise<string> => /(?:A4|Letter) \w+/u.exec((await runAo(["new", as(`${basename(from)}.pdf`), "--from", from], {})).text)?.[0] ?? "";
  expect([await paper(photo), await paper(`${photo} · A4`)]).toEqual(["Letter landscape", "A4 landscape"]);
  expect((await runAo(["new", as("half.pdf"), "--from", half], {})).text).toContain('Cut short: the file of page 1 ("half.jpg")');
  expect([await runAo(["new", as("none.pdf"), "--from", half, phone], {}), existsSync(as("none.pdf"))]).toMatchObject([{ exit: 2, text: expect.stringContaining("phone.HEIC is a HEIC picture") }, false]);
  await runAo(["open", tally], {});
  appendFileSync(join(`${tally}.ao`, "page-order.md"), 'all of "held.jpg"\nall of "held.jpg" · turn right\n');
  expect((await runAo(["save", tally], {})).exit).toBe(0);
  expect([pageLines(tally).slice(1), (await drawn(tally)).slice(1).map(quarters)]).toEqual([['A4 landscape · from "held.jpg" 160 × 120 pixels', 'A4 portrait · from "held.jpg" 160 × 120 pixels'], [UPRIGHT, "blue red yellow green"]]);
});

const opened = (deck: Uint8Array): OpenDocument => {
  const r = openPackage(deck, DEFAULT_LIMITS, ["presentation"]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
};
const partOf = (doc: OpenDocument, name: string): Uint8Array => {
  const read = partBytes(doc, name as PartName);
  return read?.ok === true ? read.bytes : new Uint8Array();
};
/** A deck of one slide that shows these JPEGs. */
function swatches(jpegs: readonly Uint8Array[]): Uint8Array {
  const plain = jpegs.map((_, k) => ({ w: 8 + k, h: 8, bands: ["1F4E79"] }));
  const doc = opened(deckOf([{ layout: "Blank", pieces: jpegs.map((_, k) => ({ kind: "picture", name: `Swatch ${k}`, box: box(1, 1 + 2 * k, 3, 1.5), media: k })) }], { media: plain }));
  const edited = (name: string, edit: (xml: string) => string) => ({ part: name as PartName, text: edit(new TextDecoder().decode(partOf(doc, name))) });
  const r = replaceParts(doc, [
    ...jpegs.map((bytes, k) => ({ part: `/ppt/media/swatch${k + 1}.jpg` as PartName, bytes })),
    edited("/ppt/slides/_rels/slide1.xml.rels", (x) => x.replace(/media\/image(\d)\.png/gu, "media/swatch$1.jpg")),
    edited("/[Content_Types].xml", (x) => x.replace("<Default ", '<Default Extension="jpg" ContentType="image/jpeg"/><Default ')),
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return savePackage(r.doc);
}

test("a picture in print colours reaches LibreOffice in the screen colours that its profile gives, one without a profile as it is, which the look says; the file keeps both", async () => {
  const [press, bare] = [held("profiled", "cmyk-v4.jpg"), solidJpeg(24, 16, [0, 255, 127, 255], 0)];
  const deck = swatches([press, bare]);
  const file = besides({ "Swatches.pptx": deck })["Swatches.pptx"] ?? "";
  const office = cannedSoffice([TALLY]);
  const look = await runAo(["look", file, "--pages", "1"], office.env);
  const sent = opened(office.sent()[0] ?? new Uint8Array());
  const { rgb, width, height } = decodePng(partOf(sent, "/ppt/media/swatch1.jpg"));
  const middle = 3 * ((height >> 1) * width + (width >> 1));
  // As LittleCMS draws the swatch under its profile; its inks read as plain RGB are 2E B7 72.
  expect([0x89, 0xba, 0xa6].every((v, k) => Math.abs(v - (rgb[middle + k] ?? 0)) <= 3)).toBe(true);
  expect([partOf(sent, "/ppt/media/swatch2.jpg"), look.text]).toEqual([bare, expect.stringContaining("slide 1: a picture there is in print colours (CMYK) with no colour profile")]);
  expect(readFileSync(file).equals(deck)).toBe(true);
});
