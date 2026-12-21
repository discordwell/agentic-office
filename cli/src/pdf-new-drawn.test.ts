// ao new on a PDF from a deck, with no LibreOffice to draw it: refused with exit 2 in words that say what to do, and
// nothing made or changed beside it. Print settings ao does not read, or written after a PDF, are refused the same
// way. What LibreOffice draws is held by pdf-new-drawn.harness.ts.
import { readdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { footerDeck } from "./testing/decks.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const sheet = textPdf([{ lines: ["Terms of the loan"] }]);

it("refuses to draw a deck with no LibreOffice here, and makes and changes nothing", async () => {
  const f = besides({ "slate.pptx": footerDeck(), "terms.pdf": sheet });
  const dir = dirname(f["slate.pptx"] ?? "");
  const before = readdirSync(dir).sort();
  const made = join(dir, "handout.pdf");
  const said = await runAo(
    ["new", made, "--from", `${f["slate.pptx"]} · 3 slides a page, lines for notes`, f["terms.pdf"] ?? ""],
    { PATH: "/nonexistent" },
  );
  expect(said.exit).toBe(2);
  expect(said.text).toBe(
    "ao: drawing slate.pptx as pages needs LibreOffice (soffice), which is not installed here. Nothing was made. Install it, or export a PDF from PowerPoint and give that PDF.",
  );
  expect(readdirSync(dir).sort()).toEqual(before);
});

it("still joins PDFs alone with no LibreOffice here", async () => {
  const f = besides({ "terms.pdf": sheet });
  const made = join(dirname(f["terms.pdf"] ?? ""), "copy.pdf");
  const said = await runAo(["new", made, "--from", f["terms.pdf"] ?? ""], { PATH: "/nonexistent" });
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toBe("copy.pdf: 1 page.");
});

it("refuses print settings it does not read, naming those it does, and makes nothing", async () => {
  const f = besides({ "slate.pptx": footerDeck() });
  const dir = dirname(f["slate.pptx"] ?? "");
  const said = await runAo(["new", join(dir, "h.pdf"), "--from", `${f["slate.pptx"]} · 5 slides a page`], {});
  expect(said.exit).toBe(2);
  expect(said.text).toContain("a handout takes 1, 2, 3, 4, 6 or 9 slides a page, as `3 slides a page`");
  expect(said.text).toContain("Nothing was made.");
  expect(readdirSync(dir)).toEqual(["slate.pptx"]);
});

it("refuses print settings written after a PDF", async () => {
  const f = besides({ "terms.pdf": sheet });
  const dir = dirname(f["terms.pdf"] ?? "");
  const said = await runAo(["new", join(dir, "h.pdf"), "--from", `${f["terms.pdf"]} · 3 slides a page`], {});
  expect(said.exit).toBe(2);
  expect(said.text).toContain("print settings are for a Word file, workbook or deck, and terms.pdf is not one");
  expect(readdirSync(dir)).toEqual(["terms.pdf"]);
});
