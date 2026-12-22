// What a save of a PDF's form left untrue in its other fields: the child's name another field gives, a day a third
// one counts from. A field is its label's own fact, so one that happens to hold the same is not named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** A page with a field under each label, its value filled in. */
function form(fields: readonly (readonly [label: string, value: string])[]): string {
  const y = (k: number): number => 740 - k * 30;
  const words = fields.map(([label], k) => `BT /F1 10 Tf 72 ${y(k) + 4} Td (${label}) Tj ET`);
  const kids = fields.map((_, k) => `${6 + k} 0 R`).join(" ");
  return written(
    "Slip.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${kids}] /DA (/Helv 10 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [${kids}] >>`,
      stream("", words.join(" ")),
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
      ...fields.map(
        ([label, value], k) =>
          `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${label}) /TU (${label}) /V (${value}) /DA (/Helv 10 Tf 0 g) /P 3 0 R /Rect [240 ${y(k)} 540 ${y(k) + 18}] >>`,
      ),
    ]),
  );
}

async function left(file: string, from: string, to: string): Promise<string[]> {
  await runAo(["open", file], {});
  const fields = join(`${file}.ao`, "fields.md");
  const text = readFileSync(fields, "utf8");
  expect(text).toContain(from);
  writeFileSync(fields, text.replace(from, to));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text.split("\n").filter((l) => l.includes(" still stands in "));
}

const CHILD = [
  ["Full name of child", "Anselm Quillhaven"],
  ["First day", "5 April 2032"],
  ["Visit", "30 March 2032, a week before 5 April"],
  ["Fee starts on", "5 April 2032"],
  ["Name of child", "Anselm Quillhaven"],
  ["Form signed", "5 April 2032"],
] as const;
const GARDEN = [CHILD[1], CHILD[3], ["Garden seen", "30 March 2032"]] as const;

describe("a form's field that gives what a save changed in another", () => {
  it("is named by its label: the day the fee starts, the day a visit counts from", async () => {
    expect(await left(form(CHILD), ": 5 April 2032", ": 19 April 2032")).toEqual([
      '"5 April 2032", changed to "19 April 2032" in fields.md line 4, still stands in fields.md line 5 ("Visit | 30 March 2032, a week before 5 April") and fields.md line 6 ("Fee starts on | 5 April 2032"). Write "19 April" and "19 April 2032" there, unless it means another date.',
    ]);
  });

  it("is named among days that each open their field", async () => {
    expect(await left(form(GARDEN), ": 5 April 2032", ": 19 April 2032")).toEqual([
      '"5 April 2032", changed to "19 April 2032" in fields.md line 3, still stands in fields.md line 4 ("Fee starts on | 5 April 2032"). Write "19 April 2032" there, unless it means another date.',
    ]);
  });

  it("is named by its label where it gives the same name, and no other field with a fact of its own", async () => {
    expect(await left(form(CHILD), "Anselm Quillhaven", "Ansel Quillhaven")).toEqual([
      '"Anselm", changed to "Ansel" in fields.md line 3, still stands in fields.md line 7 ("Name of child | Anselm Quillhaven"). Write "Ansel" there, unless it means another name.',
    ]);
  });
});
