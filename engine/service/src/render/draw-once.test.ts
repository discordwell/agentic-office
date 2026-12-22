// What renderPages asks PDFium for: a page's picture and its characters once each, never its objects, which none of its
// answer holds; and no characters where the caller has the pages' lines read beside it.
import type { EngineDoc, PdfEngine } from "@agentic-office/contracts";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import { describe, expect, it } from "vitest";
import { buildPdf } from "../core/pdf/objects/testing/build.ts";
import { renderPages } from "./index.ts";

const PDF = buildPdf(
  [
    { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>" },
    { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>" },
    { num: 4, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>" },
  ],
  "/Root 1 0 R",
);
const converter: OfficeConverter = {
  convert: () => Promise.reject(new Error("a PDF converts nothing")),
};
/** The first bytes of a PNG, to its size. */
const PNG = Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 77, 0, 0, 0, 100]);

/** An engine of blank pages that notes each page it is asked for, and how. */
function noting(): { engine: PdfEngine; asked: string[] } {
  const asked: string[] = [];
  const note =
    <T>(what: string, answer: T) =>
    (page: number): Promise<T> => {
      asked.push(`${what} ${page + 1}`);
      return Promise.resolve(answer);
    };
  const doc: EngineDoc = {
    pageCount: 2,
    chars: note("characters", []),
    objects: note("objects", []),
    annots: note("annotations", []),
    formFields: () => Promise.resolve([]),
    render: note("picture", PNG),
    close: () => undefined,
  };
  return { engine: { open: () => Promise.resolve(doc) }, asked };
}

const file = { name: "moor.pdf", bytes: PDF };
const lined = (page: number) => ({ page, lines: [`Heather ${page}`], feet: [0.5], tops: [0.4] });
const wordsOf = (r: Awaited<ReturnType<typeof renderPages>>): unknown =>
  r.ok ? r.value.pages.map((p) => [p.page, p.width, ...p.lines]) : r.refusal;

describe("what drawing a file's pages asks of PDFium", () => {
  it("is each page's picture and characters, once", async () => {
    const { engine, asked } = noting();
    await renderPages(file, { pages: null, longSidePx: 100 }, { converter, engine }, 60_000);
    expect(asked.toSorted()).toEqual(["characters 1", "characters 2", "picture 1", "picture 2"]);
  });

  it("is the pictures alone where the pages' lines are read beside it", async () => {
    const { engine, asked } = noting();
    const read = Promise.resolve([lined(1), lined(2)]);
    const drawn = await renderPages(file, { pages: [2], longSidePx: 100, lined: read }, { converter, engine }, 60_000);
    expect(asked).toEqual(["picture 2"]);
    expect(wordsOf(drawn)).toEqual([[2, 77, "Heather 2"]]);
  });

  it("is the characters too where that reading came to nothing, while there is time", async () => {
    const { engine, asked } = noting();
    const ask = { pages: null, longSidePx: 100, lined: Promise.resolve(null) };
    const drawn = await renderPages(file, ask, { converter, engine }, 60_000);
    expect(asked).toEqual(["picture 1", "picture 2", "characters 1", "characters 2"]);
    expect(wordsOf(drawn)).toEqual([[1, 77], [2, 77]]);
    let time = 3;
    const late = await renderPages(file, { ...ask, goOn: () => time-- > 0 }, { converter, engine }, 60_000);
    expect(wordsOf(late)).toEqual([[1, 77]]);
  });
});
