// A PDF in which a price is painted over in white and typed anew at the same height: the new words are read as a line, in
// the page's text and in a Word file made from it, and the old ones are named as covered.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

it("reads the words typed over a covered price apart from the ones under the cover", async () => {
  const file = written("fares.pdf", drawnPdf([[
    words(72, 90, "The gate stands open from April to October."),
    words(72, 120, "Old fare 4500 crowns."),
    `1 g 70 ${792 - 124} 160 14 re f 0 g`,
    words(72, 120, "New fare 5200 crowns."),
    words(72, 150, "Each tool goes back to its hook."),
  ]]));
  const open = await runAo(["open", file], { PATH: "" });
  expect(open.exit, open.text).toBe(0);
  const page = readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8");
  expect(page).toContain("New fare 5200 crowns.");
  expect(page).toContain("[covered on the page: Old fare 4500 crowns.]");

  const docx = file.replace(/\.pdf$/u, ".docx");
  const made = await runAo(["new", docx, "--from", file], { PATH: "" });
  expect(made.exit, made.text).toBe(0);
  expect(wordFactsOf(docx).paragraphs.map((p) => p.text).join(" ")).toBe(
    "The gate stands open from April to October. New fare 5200 crowns. Each tool goes back to its hook.",
  );
  expect(made.text).toContain("text under a box drawn over it on page 1");
}, MS);
