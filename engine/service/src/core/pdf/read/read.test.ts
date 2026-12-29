// A page as it is read: its lines put together as a person reads them, what kind of page it is, what on it nobody
// sees, and what the file has beside its pages. A file read again reads only the pages that changed.
import { expect, test } from "vitest";
import type { EngineDoc } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { dictOf, pdfArray, pdfDict, pdfName, pdfRef, pdfStream, type ObjectDoc } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { opened } from "../testing/form.ts";
import { lettersUnder } from "./covers.ts";
import type { PdfModel } from "./model.ts";
import { readPdf } from "./read.ts";
import { fakeEngineDoc, imageObject, pathObject, runChars, type FakePage, type TextRun } from "./testing/engine.ts";
import { countingAnchors, noForm } from "./testing/index.ts";

/** A file of `count` pages, 10 0 R and on by twos, their contents after each. */
const file = (count: number, { catalog = "", tree = "/MediaBox [0 0 612 792]", keys = () => "", more = [] }: { catalog?: string; tree?: string; keys?: (page: number) => string; more?: readonly BuildObject[] } = {}): Promise<ObjectDoc> =>
  opened(
    buildPdf(
      [
        { num: 1, body: `<< /Type /Catalog /Pages 2 0 R ${catalog} >>` },
        { num: 2, body: `<< /Type /Pages /Kids [${Array.from({ length: count }, (_, i) => `${10 + 2 * i} 0 R`).join(" ")}] /Count ${count} ${tree} >>` },
        ...Array.from({ length: count }, (_, i) => [{ num: 10 + 2 * i, body: `<< /Type /Page /Parent 2 0 R /Contents ${11 + 2 * i} 0 R ${keys(i)} >>` }, { num: 11 + 2 * i, body: streamBody("", "") }]).flat(),
        ...more,
      ],
      "/Root 1 0 R",
    ),
  );
const read = async (pages: readonly FakePage[], doc?: ObjectDoc): Promise<PdfModel> => readPdf({ doc: doc ?? (await file(pages.length)), engine: fakeEngineDoc(pages) }, { anchors: countingAnchors(), form: noForm });
const run = (text: string, x: number, baseline: number, more: Partial<TextRun> = {}): TextRun => ({ text, x, baseline, ...more });
const lines = (x: number, first: number, texts: readonly string[]): TextRun[] => texts.map((text, i) => run(text, x, first + 12 * i));
const blocks = (m: PdfModel, page = 0): string[] => (m.pages[page]?.blocks ?? []).map((b) => `${b.kind}: ${b.text}`);

test("a page has the size and turn it is shown with, its own or the file's, and the number a viewer prints", async () => {
  const doc = await file(4, {
    catalog: "/PageLabels << /Nums [0 << /S /r >> 2 << /S /D /P (A-) /St 3 >>] >>",
    tree: "/MediaBox [0 0 612 792] /Rotate 90",
    keys: (i) => (i === 1 ? "/Rotate 0 /MediaBox [0 0 595.28 841.89]" : ""),
  });
  const m = await read([{}, {}, {}, {}], doc);
  expect(m.pages.map((p) => [p.size, p.rotate, p.label])).toEqual([["Letter landscape", 90, "i"], ["A4 portrait", 0, "ii"], ["Letter landscape", 90, "A-3"], ["Letter landscape", 90, "A-4"]]);
});

test("lines are put together as headings, paragraphs and items, and columns are read one after the other", async () => {
  const m = await read([
    {
      runs: [
        run("Notice of public hearing", 72, 80, { size: 18 }),
        ...lines(72, 110, ["The board will hear comments on", "the proposed fee in the Board", "Room at 6 pm."]),
        ...lines(72, 160, ["Written comments may be sent", "to the Clerk."]),
        run("1. Pay the fee by", 72, 200),
        run("the first of March.", 87, 212),
        run("2. Keep the receipt.", 72, 224),
      ],
    },
    { runs: [...lines(72, 100, ["The left column holds the first", "words that a person reads on", "this page of the notice."]), ...lines(330, 100, ["The right column holds the words", "that a person reads after the", "left column has ended."])] },
  ]);
  expect(blocks(m)).toEqual([
    "heading: Notice of public hearing",
    "paragraph: The board will hear comments on the proposed fee in the Board Room at 6 pm.",
    "paragraph: Written comments may be sent to the Clerk.",
    "list_item: 1. Pay the fee by the first of March.",
    "list_item: 2. Keep the receipt.",
  ]);
  expect(blocks(m, 1)).toEqual(["paragraph: The left column holds the first words that a person reads on this page of the notice.", "paragraph: The right column holds the words that a person reads after the left column has ended."]);
});

test("words under one another in three rows are a table, read row by row, though a cell stands a little lower", async () => {
  const rows = [["Class", "Current", "New"], ["Single-family", "$6.50", "$7.25"], ["Multi-family", "$4.10", "$4.60"]];
  const m = await read([{ runs: rows.flatMap((r, i) => r.map((text, j) => run(text, 72 + 150 * j, 100 + 14 * i + (j === 0 ? 1 : 0)))) }]);
  expect(blocks(m)).toEqual([`table: ${rows.flat().join(" ")}`]);
});

test("a line at the same place of three pages is a running head, on two it is the page's own, and a page number is one", async () => {
  const pages = [1, 2, 3].map((n): FakePage => ({ runs: [run("Tolvey County notice", 72, 40), run(`Body text of page ${n} of the notice.`, 72, 200), run(`Page ${n}`, 290, 760)] }));
  const three = await read(pages);
  expect(three.pages.map((p) => p.blocks.map((b) => b.kind))).toEqual([1, 2, 3].map(() => ["header", "paragraph", "page_number"]));
  expect((await read(pages.slice(0, 2))).pages[0]?.blocks[0]?.kind).toBe("paragraph");
});

test("a page says whether it holds words, a scan, a scan with its words, both, a drawing or nothing", async () => {
  const scan = imageObject(0, { x0: 0, top: 0, x1: 612, bottom: 792 });
  const box = { x0: 72, top: 72, x1: 300, bottom: 200 };
  const m = await read([
    { runs: [run("Real text.", 72, 100)] },
    { objects: [scan] },
    { objects: [scan], runs: [run("Recognised words", 72, 100, { mode: 3, obj: 1 })] },
    { objects: [scan], runs: [run("A caption on the scan", 72, 100, { obj: 1 })] },
    { objects: [pathObject(0, box, "#ffffff")] },
    { objects: [pathObject(0, box, "#999999")] },
  ]);
  expect(m.pages.map((p) => [p.text, p.blank])).toEqual([["real", false], ["scanned", false], ["ocr_layer", false], ["mixed", false], ["none", true], ["none", false]]);
  expect(blocks(m, 2)).toEqual(["paragraph: Recognised words"]);
});

test("words that are white, drawn invisible or under a box are told, and white words on something dark are seen", async () => {
  const m = await read([
    {
      runs: [run("Seen words.", 72, 100, { obj: 0 }), run("White words", 72, 140, { color: "#ffffff", obj: 1 }), run("Invisible", 72, 180, { mode: 3, obj: 2 }), run("Covered", 72, 220, { obj: 3 })],
      objects: [pathObject(4, { x0: 60, top: 200, x1: 300, bottom: 230 }, "#000000")],
    },
    { runs: [run("Part I", 72, 100, { color: "#ffffff", obj: 1 })], objects: [pathObject(0, { x0: 60, top: 85, x1: 300, bottom: 105 }, "#000000")] },
  ]);
  expect(m.hidden).toEqual([{ fact: "invisible_text", page: 1, chars: 9 }, { fact: "white_text", page: 1, chars: 11 }, { fact: "covered_text", page: 1, chars: 7 }]);
});

test("a letter counts as hidden by what the drawn page still shows of it, and by the order of the drawing where no picture of it is had", async () => {
  const box = { x0: 60, top: 80, x1: 300, bottom: 110 };
  const page = { page: 1, w: 612, h: 792, chars: runChars({ text: "Berth 4.", x: 72, baseline: 100, obj: 0 }), objects: [pathObject(0, box, null), pathObject(1, box, "#ffffff")] };
  const hidden = async (shows: (n: number) => Promise<readonly (number | null)[]>, on = page): Promise<number> => [...(await lettersUnder(on, { stillShown: (_, letters) => shows(letters.length) })).covered].filter((i) => i !== 5).length;
  const each = (v: number | null) => (n: number): Promise<(number | null)[]> => Promise.resolve(Array.from({ length: n }, (_, k) => (k === n - 1 ? null : v)));
  expect([await hidden(each(1)), await hidden(each(0)), await hidden(() => Promise.reject(new Error("late")))]).toEqual([0, 7, 7]);
  // Letters whose typeface is not in the file, under a picture that may be clear there.
  expect(await hidden(each(null), { ...page, objects: [pathObject(0, box, null), imageObject(1, box)] })).toBe(0);
});

test("a black box is one box though it is drawn as strips, and the bars of a barcode are none", async () => {
  const strip = (k: number, top: number, w: number) => pathObject(k, { x0: 160 + 2.4 * (k % 40), top, x1: 160 + 2.4 * (k % 40) + w, bottom: top + 14 }, "#000000");
  const m = await read([{ runs: [run("Mailing label", 72, 210)], objects: [...Array.from({ length: 40 }, (_, k) => strip(k, 200, 2.4)), ...Array.from({ length: 30 }, (_, k) => strip(40 + k, 400, 1.2))] }]);
  expect(m.pages[0]?.darkBoxes.map((b) => [b.rect.x0, b.rect.x1, b.rect.top].map(Math.round))).toEqual([[160, 256, 200]]);
});

test("the file's marks, bookmarks, attached files and scripts are told, and none of the scripts is run", async () => {
  const doc = await file(1, {
    catalog: "/Outlines 50 0 R /OpenAction << /S /JavaScript /JS (app.alert(1)) >> /Names << /Dests << /Names [(hearing) [10 0 R /Fit]] >> /EmbeddedFiles << /Names [(plan.dwg) << /Type /Filespec /F (plan.dwg) /EF << /F 53 0 R >> >>] >> >>",
    keys: () => "/Annots [54 0 R 55 0 R]",
    more: [
      { num: 50, body: "<< /Type /Outlines /First 51 0 R /Last 52 0 R /Count 2 >>" },
      { num: 51, body: "<< /Title (Notice) /Parent 50 0 R /Next 52 0 R /Dest [10 0 R /XYZ 0 700 0] >>" },
      { num: 52, body: "<< /Title (Map) /Parent 50 0 R /Prev 51 0 R /A << /S /URI /URI (https://example.org) >> >>" },
      { num: 53, body: streamBody("/Type /EmbeddedFile /Subtype /application#2Facad /Params << /Size 12 >>", "DWG bytes...") },
      { num: 54, body: "<< /Type /Annot /Subtype /Highlight /Rect [72 682 300 700] /QuadPoints [72 700 300 700 72 682 300 682] /T (Legal) /Contents (Check the date) /M (D:20261201120000Z) >>" },
      { num: 55, body: "<< /Type /Annot /Subtype /Text /Rect [10 10 30 30] /IRT 54 0 R /T (Clerk) /Contents (Checked) /F 2 >>" },
    ],
  });
  const m = await read([{ runs: [run("14 January 2027", 72, 96)] }], doc);
  const [mark, reply] = m.notes;
  expect(mark).toMatchObject({ kind: "highlight", author: "Legal", text: "Check the date", on: { quoted: "14 January 2027" }, modified: "2026-12-01T12:00:00Z" });
  expect([reply?.kind, reply?.replyTo === mark?.anchor, reply?.hidden]).toEqual(["note", true, true]);
  expect(m.outline.map((o) => [o.title, o.target])).toEqual([["Notice", { page: "o10", top: 92 }], ["Map", { url: "https://example.org" }]]);
  expect(m.attachments).toEqual([{ name: "plan.dwg", bytes: 12, mime: "application/acad", where: "document" }]);
  expect([m.destinations, m.scripts.document]).toEqual([1, 1]);
});

/** The words of the pages whose letters were read of `doc`, with `more` files read before it. */
async function readAgain(doc: ObjectDoc, texts: readonly string[], more: { readonly earlier?: ObjectDoc; readonly beside?: ObjectDoc }): Promise<string[]> {
  const inner = fakeEngineDoc(texts.map((text) => ({ runs: [run(text, 72, 100)] })));
  const asked: string[] = [];
  const engine: EngineDoc = {
    ...inner,
    chars: (page) => {
      asked.push(texts[page] ?? "");
      return inner.chars(page);
    },
  };
  const m = await readPdf({ doc, engine }, { anchors: countingAnchors(), form: noForm, ...more });
  expect(m.pages.map((p) => p.lines[0]?.text)).toEqual(texts);
  return asked;
}

test("a file read again after a change reads the letters of the changed pages alone", async () => {
  const texts = ["The first page", "The second page"];
  const base = await file(2);
  expect(await readAgain(base, texts, {})).toEqual(texts);
  const [page, note] = ["12 0" as ObjRef, "90 0" as ObjRef];
  const noted = base.append(
    [
      { ref: note, value: pdfDict([["Type", pdfName("Annot")], ["Subtype", pdfName("Text")]]), why: "note" },
      { ref: page, value: pdfDict([...(dictOf(base.get(page)) ?? new Map()), ["Annots", pdfArray([pdfRef(note)])]]), why: "note" },
    ],
    new Set([90]),
  );
  const grown = await opened(noted.bytes);
  expect(await readAgain(grown, texts, { earlier: base })).toEqual([]);
  const redrawn = await opened(grown.append([{ ref: "11 0" as ObjRef, value: pdfStream([], new TextEncoder().encode("BT ET")), why: "fill" }]).bytes);
  expect(await readAgain(redrawn, texts, { earlier: grown })).toEqual(["The first page"]);
});

test("a file read beside another reads the letters of the pages that may draw otherwise, whatever the numbers of their objects", async () => {
  const made = (words: readonly string[], from: number, font: string): Promise<ObjectDoc> =>
    opened(
      buildPdf(
        [
          { num: 1, body: `<< /Type /Catalog /Pages ${from} 0 R >>` },
          { num: from, body: `<< /Type /Pages /Kids [${words.map((_, i) => `${from + 2 + 2 * i} 0 R`).join(" ")}] /Count ${words.length} >>` },
          { num: from + 1, body: `<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /${font} >> >> >>` },
          ...words.flatMap((w, i) => [
            { num: from + 2 + 2 * i, body: `<< /Type /Page /Parent ${from} 0 R /MediaBox [0 0 595 792] /Contents ${from + 3 + 2 * i} 0 R /Resources ${from + 1} 0 R >>` },
            { num: from + 3 + 2 * i, body: streamBody("", `BT /F1 12 Tf (${w}) Tj ET`) },
          ]),
        ],
        "/Root 1 0 R",
      ),
    );
  const old = await made(["Tea", "Coffee"], 40, "Helvetica");
  await readAgain(old, ["Tea", "Coffee"], {});
  expect(await readAgain(await made(["Coffee", "Pea"], 7, "Helvetica"), ["Coffee", "Pea"], { beside: old })).toEqual(["Pea"]);
  expect(await readAgain(await made(["Tea"], 7, "Courier"), ["Tea"], { beside: old })).toEqual(["Tea"]);
});
