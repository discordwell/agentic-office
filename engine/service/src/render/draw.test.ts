// renderPages' refusal for a PDF that PDFium does not open: past PDFium's open deadline is the deadline code, as a
// conversion past its deadline is, and a file PDFium cannot load is load_failed (RenderRefusalCode).
import type { PdfEngine } from "@agentic-office/contracts";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import { describe, expect, test } from "vitest";
import { buildPdf } from "../core/pdf/objects/testing/build.ts";
import { renderPages } from "./index.ts";

const PDF = buildPdf(
  [
    { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
    { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>" },
  ],
  "/Root 1 0 R",
);
const noConversion: OfficeConverter = {
  convert: () => Promise.reject(new Error("a PDF converts nothing")),
};
const answering = (refused: "deadline" | "malformed"): PdfEngine => ({
  open: () => Promise.resolve({ refused }),
});

describe("renderPages when PDFium does not open the PDF", () => {
  test.each([
    ["deadline", "deadline"],
    ["malformed", "load_failed"],
  ] as const)("PDFium's %s answer is refused as %s", async (refused, code) => {
    const drawn = await renderPages(
      { bytes: PDF, name: "slow.pdf" },
      { pages: [1], longSidePx: 100 },
      { converter: noConversion, engine: answering(refused) },
      60_000,
    );
    expect(drawn).toMatchObject({ ok: false, refusal: { code } });
  });
});
