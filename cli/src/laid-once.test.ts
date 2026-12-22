// A save lays the file it wrote out once, however many of its lines ask for the pages: the page numbers of a table of
// contents, the count a NUMPAGES field shows, and what a reader would mind of where a page ends. A stand-in soffice
// counts what it is given.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { para, textPdf, toc, withTocStyles, writtenEntries, PAGE_BREAK } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const guide = (): string =>
  withTocStyles(
    wordFile(
      "Bothy guide.docx",
      [
        para("Contents"),
        toc([
          [1, "Stove", "9"],
          [1, "Beds", "9"],
        ]),
        PAGE_BREAK,
        para("Stove", "Heading1"),
        para("The stove burns peat and dry birch."),
        PAGE_BREAK,
        para("Beds", "Heading1"),
        para("Eight people sleep on the upper shelf."),
      ].join(""),
    ),
  );
const PAGES = [
  ["Contents", "Stove 9", "Beds 9", "1 of 1"],
  ["Stove", "The stove burns peat and dry birch."],
  ["Beds", "Eight people sleep on the lower shelf."],
];

describe("a save that turns a table of contents and a page count", () => {
  it("lays the file out once", async () => {
    const file = guide();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) => l.replace("upper shelf", "lower shelf").replace("# Stove", "# Stove and fuel")),
    );
    const feet = join(`${file}.ao`, "header-footer.md");
    writeFileSync(feet, `${readFileSync(feet, "utf8")}[section 1 · footer] ⟦field PAGE⟧ of ⟦field NUMPAGES⟧\n`);
    const now = PAGES.map((p) => p.map((l) => l.replace(/^Stove/u, "Stove and fuel")));
    const soffice = cannedSoffice([textPdf(now)]);
    const saved = await runAo(["save", file], soffice.env);
    expect(saved.exit, saved.text).toBe(0);
    expect({
      entries: writtenEntries(file),
      counted: saved.text.includes("⟦field NUMPAGES⟧ holds 3"),
      drawings: soffice.sent().length,
    }).toEqual({ entries: ["1 Stove and fuel⇥2", "1 Beds⇥3"], counted: true, drawings: 1 });
  });
});
