// The pages of a file read as lines alone, a long one's by several readers at once: each page's words and where they
// stand are those a drawing of the file gives, page by page in order.
import { describe, expect, it } from "vitest";
import { pdfiumEngine, type PdfiumEngine } from "@agentic-office/runtime/pdf";
import { linesOfPages, openDrawing } from "@agentic-office/service/render";
import { textPdf } from "./testing/toc.ts";

const converter = { convert: () => Promise.reject(new Error("a PDF is not converted")) };
const pages = (n: number): string[][] =>
  Array.from({ length: n }, (_, k) => [`Tide table ${k + 1}`, `High water\tat ${k % 12}:40`, "The slack lasts an hour."].slice(k % 2));

describe("a file's pages read as lines alone", () => {
  it.each([1, 11, 40])("are those of its drawing, for %i pages", async (n) => {
    const file = { name: "tides.pdf", bytes: textPdf(pages(n)) };
    const engines: PdfiumEngine[] = [];
    const engine = (k: number): PdfiumEngine => (engines[k] ??= pdfiumEngine());
    const read = await linesOfPages(file, { converter, engine }, 60_000);
    const drawn = await openDrawing(file, { converter, engine: engine(0) }, 60_000);
    if (!read.ok || !drawn.ok) throw new Error("not read");
    expect(read.value.pages).toEqual(
      drawn.value.pages.map((p) => ({
        page: p.page,
        lines: p.lines.map((l) => l.text),
        feet: p.lines.map((l) => l.rect.bottom / p.h),
        tops: p.lines.map((l) => l.rect.top / p.h),
        high: p.h,
      })),
    );
    expect(read.value.pages).toHaveLength(n);
    drawn.value.close();
    await Promise.all(engines.map((e) => e.close()));
  });
});
