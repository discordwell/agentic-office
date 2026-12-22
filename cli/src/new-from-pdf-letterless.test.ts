// ao new <file.docx> --from <file.pdf>: a sign the PDF draws with no letter behind it, a control character in its text as
// a formula's tall bracket is, stops no Word file: its words are whole, and the answer says where the sign stood.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

it("makes the file without a control character and says where it stood", async () => {
  const pdf = written(
    "sums.pdf",
    drawnPdf([
      [words(72, 90, "The gate stands open."), words(72, 120, "A sum \u0001 of parts holds here."), words(72, 150, "Its half\u0010is less.")],
      [words(72, 90, "\u0012The rest follows.")],
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(made.exit, made.text).toBe(0);
  expect(wordFactsOf(docx).paragraphs.map((p) => p.text)).toEqual([
    "The gate stands open.",
    "A sum of parts holds here.",
    "Its half is less.",
    "The rest follows.",
  ]);
  const said = made.text.split("\n").filter((l) => l.includes("gives no letter for"));
  expect(said).toHaveLength(1);
  for (const place of ['"open. A sum" (page 1)', 'Its half" (page 1)', "before any word of page 2"]) expect(said[0]).toContain(place);
}, MS);
