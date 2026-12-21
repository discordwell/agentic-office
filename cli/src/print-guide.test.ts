// Where a model learns that a Word file, workbook or deck can become PDF pages: a row of ao's usage after the PDFs'
// row, page-order.md's head beside its line that brings pages in, and ao mcp's new tool. The forms they show are the
// forms ao reads; README.md's line naming page-order.md stays as it was.
import { afterEach, expect, it } from "vitest";
import { readPrint } from "@agentic-office/service/print";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

it("ao's usage gives drawing a Word file, workbook or deck a row of its own after the PDFs' row", async () => {
  const usage = (await runAo([], {})).text.split("\n");
  const pdfs = usage.findIndex((l) => l.includes("ao new <file.pdf> --from <a.pdf>"));
  const drawn = usage.findIndex((l) => l.includes('ao new <file.pdf> --from "<talk.pptx> · <settings>"'));
  expect(drawn).toBe(pdfs + 1);
  expect(usage[drawn]).toContain("draw a Word file, workbook or deck as PDF pages through LibreOffice");
  for (const words of ["3 slides a page, lines for notes", "slides with notes", "hidden slides too"])
    expect(readPrint("deck", words).ok).toBe(true);
  expect(readPrint("workbook", 'as set · sheets "A", "B"').ok).toBe(true);
  expect(readPrint("word", "with changes").ok).toBe(true);
});

it("page-order.md's head shows a deck brought in drawn, and the settings of each kind, as ao reads them", async () => {
  const file = besides({ "tarn.pdf": textPdf([{ lines: ["Tarn"] }]) })["tarn.pdf"] ?? "";
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const head = folderLines(file, "page-order.md").filter((l) => l.startsWith("#"));
  expect(head).toContain(
    '# A Word file, workbook or deck comes in drawn as pages: `all of "talk.pptx" · 3 slides a page, lines for notes`.',
  );
  expect(head.find((l) => l.startsWith("# Its settings after `·`:"))).toBeDefined();
});

it("ao mcp's new tool says a Word file, workbook or deck among its PDFs is drawn as pages", async () => {
  const s = aoServer({ PATH: "" });
  const tool = s.service.tools.find((t) => t.name === "new");
  await s.close();
  expect(tool?.description).toContain(
    'A Word file, workbook or deck among them is drawn as pages by LibreOffice, print settings after " · ", as "talk.pptx · 3 slides a page".',
  );
});
